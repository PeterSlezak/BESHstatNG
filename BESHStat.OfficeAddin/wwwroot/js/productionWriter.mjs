import { createRangeCapture } from "./rangeCapture.mjs";
import { tablePresenter, applyPresentation, loadPresentation, readPresentation, presentationMatches } from "./tablePresentation.mjs";
import { allocateWorksheetName, validWorksheetName, worksheetNameKey } from "./worksheetNames.mjs";
import { isPngImage, isWorksheetPlot, renderWorksheetPlot } from "./worksheetPlotImages.mjs";
import { worksheetArea, plotGeometryProperties as plotProperties, measurePlotLane,
    newWorksheetPlotBoxes, fitNewWorksheetPlot, proposedPlotDimensions } from "./worksheetPlotLayout.mjs";
import { correspondenceTileWitness } from "./correspondenceSourceWitness.mjs";
import { canWriteNativeChart, nativeBacking, createWorksheetNativeChart, configureWorksheetNativeChart,
    loadWorksheetNativeChart, verifyWorksheetNativeChart, configureWorksheetChartLegend, configureWorksheetNativePointLabels,
    writeWorksheetChartBacking, validNativeScatter, worksheetChartProbe, ownsWorksheetNativeState, isPortableNative,
    loadWorksheetBackingFormulas, worksheetBackingFormulasMatch,
    isCorrespondenceMap, usesEqualPlotUnits, fitWorksheetCorrespondencePlotArea, fitWorksheetPcaScorePlotArea,
    isDendrogram, fitWorksheetDendrogramPlotArea } from "./worksheetNativeCharts.mjs";

// Production session protocol v1. Common table wire v1 remains unchanged.
// Explicit table wire v2 adds portable error descriptors displayed as quoted text.
// Tokens prove continuity of this Office document object, never a durable workbook ID.
const MAX = 10000, CHUNK = 2000;
const SNAPSHOT_BYTES = 64 * 1024 * 1024, SNAPSHOT_CELL_BYTES = 128;
const MAX_SNAPSHOT_CELLS = SNAPSHOT_BYTES / SNAPSHOT_CELL_BYTES;
const MAX_CORRESPONDENCE_POSITIONS = 500000, MAX_CORRESPONDENCE_COLUMNS = 257, MAX_CORRESPONDENCE_TILES = 512;
const MAX_OUTPUT_GRAPH_BYTES = 192 * 1024 * 1024, OUTPUT_CELL_ESTIMATE = 384;
const OUTPUT_TILE_CELLS = 500;
const pcoaPlotIds = ["pcoa-map", "pcoa-scree", "pcoa-cumulative", "pcoa-shepard"];
const ordinalPlotIds = ["plot-ordinal.tau-b", "plot-ordinal.tau-c", "plot-ordinal.gamma", "plot-ordinal.somers"];
const fail = code => { throw Object.assign(new Error(code), { safeCode: code }); };
const boundedText = (s, max = 256) => typeof s === "string" && s.length > 0 && s.length <= max && !/[\u0000-\u001f\u007f]/.test(s);
const integer = (n, max) => Number.isSafeInteger(n) && n > 0 && n <= max;
const equal = (a, b) => JSON.stringify(a) === JSON.stringify(b);
function column(n) { let s = ""; for (; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; }
const area = worksheetArea;
const box = b => b && integer(b.startRow, 1048576) && integer(b.endRow, 1048576) && integer(b.startColumn, 16384) && integer(b.endColumn, 16384) && b.endRow >= b.startRow && b.endColumn >= b.startColumn;
const intersects = (a, b) => a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn;
function eventBounds(address) {
    if (typeof address !== "string") return null;
    const unqualified = address.slice(address.lastIndexOf("!") + 1);
    const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i.exec(unqualified);
    if (!match) return null;
    const parseColumn = name => [...name.toUpperCase()].reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0);
    const bounds = { startRow: Number(match[2]), endRow: Number(match[4] ?? match[2]),
        startColumn: parseColumn(match[1]), endColumn: parseColumn(match[3] ?? match[1]) };
    return box(bounds) ? bounds : null;
}
const code = e => e?.safeCode || (e?.code === "InvalidSelection" ? "input.invalid-selection"
    : ["ItemNotFound", "InvalidObjectPath"].includes(e?.code) ? "user.document-changed" : "host.operation-failed");
const outcome = (state, code, mutationMayHaveOccurred = false, confirmedWrittenIds = [], confirmationRequired = null, overwriteApproved = null) =>
    ({ state, code, mutationMayHaveOccurred, confirmedWrittenIds, confirmationRequired, overwriteApproved });

// Explicit, memory-only diagnostics. Never retain native arguments, exceptions or workbook data.
let traceEnabled = false, traceEntries = [], traceSequence = 0;
export function enableWriterTrace(enabled = true) { traceEnabled = enabled === true; traceEntries = []; traceSequence = 0; }
export function getWriterTrace() { return traceEntries.map(entry => ({ ...entry })); }
function trace(op, stage, detail = "") {
    if (!traceEnabled) return;
    traceEntries.push({ sequence: ++traceSequence, ms: Math.min(60000, Math.max(0, Math.round(performance.now() - (op?.started ?? performance.now())))),
        stage, detail, mutation: op?.mutation === true, invalidated: op?.invalidated === true });
    if (traceEntries.length > 256) traceEntries.shift();
}
function traceResult(op, result) {
    trace(op, "writer.result", result.code);
    if (traceEnabled) Object.assign(traceEntries.at(-1), { state: result.state, confirmedWritten: result.confirmedWrittenIds.length,
        mutationMayHaveOccurred: result.mutationMayHaveOccurred });
}
const representation = value => value === null ? "null" : typeof value === "string"
    ? /^#[0-9a-f]{6}$/i.test(value) ? "hex6" : /^[a-z]+$/i.test(value) ? "letters" : "other-string" : typeof value;
function portableError(value) {
    let error;
    try { error = JSON.parse(value.textValue); } catch { fail("output.rejected"); }
    if (!error || typeof error !== "object" || Array.isArray(error) ||
        !equal(Object.keys(error).sort(), ["code", "detail", "display", "kind", "nativeCode", "original"]) ||
        !Number.isInteger(error.kind) || error.kind < 0 || error.kind > 9 || !boundedText(error.code) ||
        typeof error.display !== "string" || !error.display.length || error.display.length > 32767 ||
        (error.nativeCode !== null && (!Number.isInteger(error.nativeCode) || error.nativeCode < -2147483648 || error.nativeCode > 2147483647)) ||
        [error.original, error.detail].some(text => text !== null && (typeof text !== "string" || text.length > 32767))) fail("output.rejected");
    return error;
}
const displayed = v => v.kind === "portable-error" ? portableError(v).display : v.kind === "blank" ? "" : v.kind === "number" ? v.numberValue : v.kind === "boolean" ? v.booleanValue : v.textValue;

export function matchesNativeOutputValue(actual, value, web = false) {
    const expected = displayed(value);
    if (value.kind !== "number") return actual === expected;
    if (typeof actual !== "number" || !Number.isFinite(actual) || !Number.isFinite(expected)) return false;
    if (actual === expected) return true;
    // Genuine Excel Online stores noninteger results at 15 significant digits.
    // Match only that exact round-trip, never an epsilon band or a coercion.
    // Integer loss and underflow remain failures. The wire/Core value is untouched.
    if (!web || Number.isInteger(expected)) return false;
    const native = Number(expected.toPrecision(15));
    return native !== 0 && Number.isFinite(native) && actual === native;
}

export function validateProductionPlan(plan, intent, plots = []) {
    const correspondencePlots = Array.isArray(plots) && plots.length <= 5 && plots.every(plot =>
        plot?.artifactScoped === true && ["ca-map", "ca-row-contribution-1", "ca-row-contribution-2",
            "ca-column-contribution-1", "ca-column-contribution-2"].includes(plot.artifactId));
    const linearPlots = Array.isArray(plots) && plots.length === 4 && plots.every((plot, i) =>
        plot?.artifactId === ["plot-regression-observed-fitted", "plot-regression-residual-fitted",
            "plot-regression-weighted-residual-fitted", "plot-regression-influence"][i]);
    const pcoaPlots = Array.isArray(plots) && plots.length === pcoaPlotIds.length &&
        pcoaPlotIds.every((id, index) => plots[index]?.artifactId === id) && isPcoaChartReport(plan, plots);
    const manovaPlots = Array.isArray(plots) && plots.length > 0 && Array.isArray(plan?.tables) &&
        ["table-manova-primary", "table-manova-model", "table-manova-counts"].every(id =>
            plan.tables.some(table => table?.artifactId === id)) &&
        plots.every(plot => plot?.manovaReport === true && plot.artifactScoped === true &&
            ["office.xy", "office.png"].includes(plot.renderer));
    if (![1, 2].includes(plan?.schemaVersion) || !intent || ![0, 1].includes(intent.destination) || plan.target?.destination !== intent.destination ||
        plan.target?.worksheetName !== intent.worksheetName || plan.target?.startRow !== intent.startRow || plan.target?.startColumn !== intent.startColumn ||
        !boundedText(intent.planIdentity) || !boundedText(intent.targetIdentity, 1024) || !boundedText(intent.workbookIdentity, 1024) ||
        !boundedText(intent.worksheetName, 31) || !Array.isArray(intent.regions) || !Array.isArray(plan.tables) || !plan.tables.length ||
        plan.tables.length > 64 || plan.tableCount !== plan.tables.length || !Array.isArray(plots) ||
        (plots.length >= 4 && !correspondencePlots && !linearPlots && !manovaPlots && !pcoaPlots &&
            (plots.length !== 4 || !plots.every((plot, index) => plot?.artifactId === ordinalPlotIds[index]))) ||
        plan.tables.length + plots.length !== intent.regions.length || (intent.guards?.length ?? 0) !== plots.length ||
        intent.reservations?.length) fail("output.rejected");
    let bytes = 0, portableErrors = 0;
    const ids = new Set();
    for (let i = 0; i < plan.tables.length; i++) {
        const t = plan.tables[i], r = intent.regions[i], b = t.bounds;
        if (!box(b) || !boundedText(t.artifactId) || ids.has(t.artifactId) || t.autoFit !== false || !Array.isArray(t.cells) ||
            t.rowCount !== b.endRow - b.startRow + 1 || t.columnCount !== b.endColumn - b.startColumn + 1 ||
            t.cells.length !== t.rowCount * t.columnCount || r.artifactId !== t.artifactId || r.mayMutate !== true || !equal(r.bounds, b) ||
            plan.tables.slice(0, i).some(p => intersects(p.bounds, b))) fail("output.rejected");
        ids.add(t.artifactId);
        for (let j = 0; j < t.cells.length; j++) {
            const c = t.cells[j], v = c.value;
            if (c.row !== Math.floor(j / t.columnCount) || c.column !== j % t.columnCount || !v ||
                !(["blank", "number", "text", "boolean"].includes(v.kind) || (plan.schemaVersion === 2 && v.kind === "portable-error")) || typeof c.numberFormat !== "string" || c.numberFormat.length > 256 ||
                !["Body", "Title", "TopColumnHeader", "LeftRowHeader", "Footer"].includes(c.role) ||
                typeof c.strongEmphasis !== "boolean" || typeof c.isPValue !== "boolean" || typeof c.isSignificant !== "boolean" ||
                (v.kind === "number" && (typeof v.numberValue !== "number" || !Number.isFinite(v.numberValue))) ||
                (v.kind === "text" && (typeof v.textValue !== "string" || v.textValue.length > 32767)) ||
                (v.kind === "boolean" && typeof v.booleanValue !== "boolean") ||
                (v.kind === "portable-error" && (typeof v.textValue !== "string" || v.textValue.length > 32767 || c.isSignificant))) fail("output.rejected");
            if (!equal(Object.keys(v).sort(), ["booleanValue", "kind", "numberValue", "textValue"]) ||
                (v.kind !== "number" && v.numberValue !== null) || (!["text", "portable-error"].includes(v.kind) && v.textValue !== null) ||
                (v.kind !== "boolean" && v.booleanValue !== null)) fail("output.rejected");
            if (v.kind === "portable-error") { portableError(v); portableErrors++; }
            bytes += OUTPUT_CELL_ESTIMATE + 2 * ((v.textValue?.length || 0) + c.numberFormat.length);
            if (bytes > MAX_OUTPUT_GRAPH_BYTES) fail("output.resource-limit");
        }
    }
    if (plan.schemaVersion === 2 && portableErrors === 0) fail("output.rejected");
    if (plots.some(plot => plot?.placement !== plots[0]?.placement ||
        Boolean(plot?.artifactScoped) !== Boolean(plots[0]?.artifactScoped) ||
        Boolean(plot?.reviewRoute) !== Boolean(plots[0]?.reviewRoute)) ||
        (plots[0]?.placement != null && ![0, 1, 2].includes(plots[0].placement))) fail("output.rejected");
    for (let i = 0; i < plots.length; i++) {
        const plot = plots[i], region = intent.regions[plan.tables.length + i];
        if (plot?.manovaReport === true && !manovaPlots || !isWorksheetPlot(plot) || !box(plot.bounds) || ids.has(plot.artifactId) ||
            (requiresRouteReview(plot) && (plot.placement == null || typeof plot.allowStaticImage !== "boolean" ||
                plot.renderer === "office.png" && !plot.allowStaticImage ||
                plot.legacyImageOnly === true && (plot.renderer != null || !plot.allowStaticImage))) ||
            ((plot.helperAllowance ?? null) !== (plots[0].helperAllowance ?? null)) ||
            (plot.helperAllowance != null && (!Number.isSafeInteger(plot.helperAllowance) || plot.helperAllowance < 0)) ||
            (plot.renderer != null && (!(isPortableNative(plot) || plot.renderer === "office.png") ||
                plot.placement == null || plot.chartProbe?.code !== "workbook.ok" ||
                (isPortableNative(plot) && (!validNativeScatter(plot.scatter, plot.artifactId) ||
                    (plot.renderer === "office.columns") !== (plot.scatter.columns != null) ||
                    typeof plot.scatter.displayTitle !== "boolean" || typeof plot.scatter.showLegend !== "boolean" ||
                    !(integer(plot.scatter.helperPositions, 10000) || plot.artifactId === "plot-jitter-plot" &&
                        plot.scatter.helperPositions === 0 && plot.scatter.jitterGroupAxis != null))))) ||
            plot.bounds.endRow - plot.bounds.startRow + 1 > 84 || plot.bounds.endColumn - plot.bounds.startColumn + 1 > 16 ||
            region.artifactId !== plot.artifactId || region.mayMutate !== true || !equal(region.bounds, plot.bounds) ||
            !equal(intent.guards[i], plot.bounds) || plan.tables.some(table => intersects(table.bounds, plot.bounds)) ||
            plots.slice(0, i).some(prior => intersects(prior.bounds, plot.bounds))) fail("output.rejected");
        ids.add(plot.artifactId);
    }
}

function requiresRouteReview(plot) {
    return plot?.artifactScoped === true || plot?.reviewRoute === true;
}

function exceedsChartTableBatch(plan) {
    return plan.tables.reduce((total, table) =>
        total + table.cells.reduce((bytes, cell) =>
            bytes + 1200 + 8 * ((cell.value.textValue?.length ?? 0) + cell.numberFormat.length), 0), 0) > 2_500_000;
}

function isPcoaChartReport(plan, plots) {
    return plots.length > 0 && Array.isArray(plan?.tables) && plan.tables.some(table => table?.artifactId === "pcoa-summary") &&
        plots.every(plot => plot?.artifactScoped === true && pcoaPlotIds.includes(plot.artifactId));
}

function permitsTiledChartReport(plan, plots) {
    return plots[0]?.manovaReport === true || isPcoaChartReport(plan, plots);
}

function tileOutputTables(plan, plots) {
    if (permitsTiledChartReport(plan, plots) && exceedsChartTableBatch(plan)) return true;
    return plan.tables.reduce((total, table) => total + table.cells.length, 0) > MAX;
}

function* outputTiles(table) {
    const height = Math.max(1, Math.floor(OUTPUT_TILE_CELLS / table.columnCount));
    for (let row = 0; row < table.rowCount; row += height)
        for (let column = 0; column < table.columnCount; column += OUTPUT_TILE_CELLS) {
            const rows = Math.min(height, table.rowCount - row), cols = Math.min(OUTPUT_TILE_CELLS, table.columnCount - column);
            const startRow = table.bounds.startRow + row, startColumn = table.bounds.startColumn + column;
            yield { row, column, rows, cols, bounds: { startRow, startColumn, endRow: startRow + rows - 1, endColumn: startColumn + cols - 1 } };
        }
}

export function createProductionWriter(scope = globalThis, {
    timeoutMs = 30000, renderPlot = renderWorksheetPlot, getWorksheetViewport = null
} = {}) {
    let disposed = false, busy = false, uncertain = false, epoch = 0, source = null, prepared = null, operation = null;
    let recovery = null;
    let outputUpload = null;
    let listeners = [], pickingOutput = false, outputRevision = 0;
    const workbookIdentities = new WeakMap();
    const encoder = new TextEncoder();
    async function fragmentDigest(fragment) {
        const digest = await (scope.crypto?.subtle ?? globalThis.crypto.subtle).digest("SHA-256", encoder.encode(fragment));
        return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, "0")).join("");
    }
    const ranges = createRangeCapture(scope, {
        begin: async output => { clearOutput(); if (output && source) { await observe({ cancelled: false }, source); pickingOutput = true; } },
        end: async (output, expected) => {
            if (output && source) {
                const pinned = source, op = { cancelled: false }; checkpoint(op, pinned);
                await scope.Excel.run(async context => {
                    const selected = loadSelection(context); await context.sync(); checkpoint(op, pinned);
                    const selection = meta(selected);
                    if (expected && Object.keys(selection).some(k => selection[k] !== expected[k])) fail("user.document-changed");
                    pinned.selection = selection;
                    if (pinned.entered) pinned.activeSheet = { worksheetId: selection.worksheetId, worksheetName: selection.worksheetName };
                });
                await observe(op, pinned);
            }
            pickingOutput = false;
        },
        abort: async () => { pickingOutput = false; invalidate(); }
    });
    const document = () => scope.Office?.context?.document;
    function workbookIdentity(current) {
        if (!current || typeof current !== "object" || !scope.crypto?.randomUUID) fail("user.document-changed");
        if (!workbookIdentities.has(current)) workbookIdentities.set(current, token());
        return workbookIdentities.get(current);
    }
    const token = () => scope.crypto.randomUUID();
    function clearOutput() { outputRevision++; prepared = null; outputUpload = null; }
    function checkOutputRevision(revision) { if (revision !== outputRevision) fail("output.consent-stale"); }
    function invalidate() { pickingOutput = false; epoch++; source = null; clearOutput(); if (operation) { operation.cancelled = true; operation.invalidated = true; } }
    function checkpoint(op, pinned = source) {
        if (disposed || op.cancelled || op.timedOut) fail("user.cancelled");
        if (!pinned || pinned.epoch !== epoch || document() !== pinned.document) fail("user.document-changed");
    }
    async function guarded(action, writing = false, capture = false, recoveryRead = false) {
        if (capture) trace(operation, "capture.guard", uncertain ? "uncertain" : busy ? "busy" : disposed ? "disposed" : "available");
        if (disposed || busy) return writing ? outcome(2, "output.rejected") : { code: disposed ? "user.cancelled" : "host.busy" };
        if (uncertain && !recoveryRead) return writing ? outcome(2, "output.rejected") : { code: "output.mutation-uncertain" };
        busy = true;
        const op = { cancelled: false, mutation: false, required: null, approved: null, started: performance.now() };
        operation = op;
        let timer, settled = false;
        const release = () => { if (operation === op) { operation = null; busy = false; } };
        // A timer cannot settle an Office.js Promise. Keep the lease until native work ends.
        const pending = Promise.resolve().then(() => action(op));
        pending.then(() => { settled = true; if (op.timedOut) release(); }, () => { settled = true; if (op.timedOut) release(); });
        try {
            const result = await Promise.race([pending, new Promise((resolve, reject) => {
                timer = setTimeout(() => { op.cancelled = true; op.timedOut = true; trace(op, "operation.timeout");
                    if (op.completed) resolve(op.completed);
                    else reject(Object.assign(new Error(), { safeCode: "input.time-budget" })); }, timeoutMs);
            })]);
            if (writing) traceResult(op, result);
            return result;
        } catch (e) {
            trace(op, "operation.failure", !e?.safeCode ? op.nativeException || typeof e?.code === "string" || e?.name === "RichApi.Error" ? "native-exception" : "adapter-exception"
                : op.invalidated && ["user.document-changed", "user.cancelled"].includes(e.safeCode) ? "lifecycle-invalidation" : "safety-check");
            if (writing && op.completed) { traceResult(op, op.completed); return op.completed; }
            if (writing) { uncertain ||= op.mutation; const why = code(e); const result = outcome(op.mutation ? 4 : 2, op.mutation ? "output.mutation-uncertain" :
                why.startsWith("output.") ? why : ["user.document-changed", "input.preview-stale"].includes(why) ? "output.consent-stale" : "output.rejected", op.mutation, op.confirmed ?? [], op.required, op.approved);
                if (op.mutation) {
                    clearOutput();
                    if (op.recovery && !op.invalidated && source === op.recovery.pinned) {
                        recovery = op.recovery;
                        result.recoveryAttempt = recovery.id;
                    } else { source = null; epoch++; ranges.retire(); }
                }
                traceResult(op, result); return result; }
            return { code: code(e), ...(e?.chartArtifactId && { chartArtifactId: e.chartArtifactId }) };
        } finally { clearTimeout(timer); if (settled) release(); }
    }
    async function detach() {
        const old = listeners; listeners = [];
        for (const owner of new Set(old.map(result => result.context))) try {
            await scope.Excel.run(owner, async context => { for (const result of old) if (result.context === owner) result.remove(); await context.sync(); });
        } catch { /* Closed host; callbacks remain inert after disposal/source retirement. */ }
    }
    async function sourceWorkbookDisplayName(op, pinned) {
        checkpoint(op, pinned);
        if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.7") !== true) return null;
        try {
            return await scope.Excel.run(async context => {
                checkpoint(op, pinned);
                const workbook = context.workbook;
                if (typeof workbook.load !== "function") return null;
                workbook.load("name");
                await context.sync();
                checkpoint(op, pinned);
                const name = workbook.name;
                // Excel Workbook.name is display metadata. Discard a malformed host response
                // containing a path, query, drive qualifier or control characters.
                return boundedText(name, 1024) && name.trim() && !/[\\/?\u0080-\u009f]/.test(name) &&
                    !/^[a-z][a-z0-9+.-]*:/i.test(name.trimStart()) ? name : null;
            });
        } catch (error) {
            checkpoint(op, pinned);
            if (["ApiNotFound", "NotImplemented"].includes(error?.code)) return null;
            throw error;
        }
    }
    async function watch(op, pinned) {
        await detach(); checkpoint(op, pinned);
        await scope.Excel.run(async context => {
            checkpoint(op, pinned);
            const sheets = context.workbook.worksheets;
            const changed = () => { if (!disposed && source === pinned) {
                epoch++; clearOutput();
                if (operation) operation.invalidated = true;
                trace(operation, "lifecycle.event", operation?.mutation ? "after-mutation-queued" : "before-mutation");
                // Own mutations cannot turn an observed completion into a cancellation.
                if (!operation?.mutation) try { void pinned.callback?.invokeMethodAsync("SourceInvalidated", pinned.token).catch(() => {}); } catch { /* Disposed callback. */ }
            } };
            const cellsChanged = args => {
                if (disposed || source !== pinned) return;
                const bounds = eventBounds(args?.address);
                const ownTile = operation?.activeOutputTile;
                if (ownTile && ownTile.sheetId === args?.worksheetId && bounds &&
                    Object.keys(ownTile.bounds).every(key => ownTile.bounds[key] === bounds[key])) return;
                clearOutput();
                if (boundedText(args?.worksheetId, 1024) && bounds) {
                    if (!outputSources(pinned, args.worksheetId).some(sourceBounds => intersects(bounds, sourceBounds))) return;
                }
                changed();
            };
            const sheetAdded = args => {
                if (disposed || source !== pinned) return;
                clearOutput();
                if (operation?.creatingSheet || boundedText(args?.worksheetId, 1024)) return;
                changed();
            };
            const selectionChanged = () => {
                if (pickingOutput) { clearOutput(); return; }
                if (pinned.scalarPlacement) return;
                changed();
            };
            const sheetActivated = () => {
                if (pickingOutput) { clearOutput(); return; }
                changed();
            };
            const events = [[sheets.onChanged, cellsChanged], [sheets.onSelectionChanged, selectionChanged],
                [sheets.onNameChanged, changed], [sheets.onDeleted, changed], [sheets.onAdded, sheetAdded],
                [sheets.onActivated, sheetActivated], [sheets.onProtectionChanged, changed],
                [sheets.onFormatChanged, cellsChanged], [context.workbook.onActivated, changed]];
            for (const [event, handler] of events) {
                if (typeof event?.add !== "function") fail("office.unsupported-api");
                listeners.push(event.add(handler));
            }
            await context.sync(); checkpoint(op, pinned);
        });
    }
    function meta(range) {
        return { worksheetId: range.worksheet.id, worksheetName: range.worksheet.name, startRow: range.rowIndex + 1,
            startColumn: range.columnIndex + 1, rowCount: range.rowCount, columnCount: range.columnCount };
    }
    function loadSelection(context) {
        const range = context.workbook.getSelectedRange();
        range.load("rowIndex,columnIndex,rowCount,columnCount"); range.worksheet.load("id,name"); return range;
    }
    function loadActiveSheet(context) {
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        sheet.load("id,name");
        return sheet;
    }
    function checkEnteredWorksheet(sheet, expected) {
        if (sheet.id !== expected.worksheetId || sheet.name !== expected.worksheetName)
            fail("user.document-changed");
    }
    function loadEnteredSheet(context, pinned) {
        const sheet = context.workbook.worksheets.getItem(pinned.entered.worksheetId);
        sheet.load("id,name");
        return sheet;
    }
    function scalar(value, type, format) {
        const kind = { Empty: 0, Integer: 1, Double: 1, String: 2, Boolean: 3, Error: 4 }[type];
        if (kind === undefined || typeof format !== "string" || (kind === 1 && !Number.isFinite(value))) fail("host.invalid-response");
        return [kind, kind === 1 ? value : 0, [2, 4].includes(kind) ? value : "", kind === 3 ? value : false, format];
    }
    async function observe(op, pinned, expected = null) {
        if (pinned.entered) {
            await scope.Excel.run(async context => {
                checkpoint(op, pinned);
                const sheet = loadEnteredSheet(context, pinned), active = loadActiveSheet(context);
                await context.sync(); checkpoint(op, pinned);
                checkEnteredWorksheet(sheet, pinned.entered);
                checkEnteredWorksheet(active, pinned.activeSheet);
            });
            return;
        }
        if (pinned.paired) return observePaired(op, pinned);
        if (pinned.correspondenceTiles) return observeCorrespondence(op, pinned);
        const parts = pinned.parts || [pinned];
        let bytes = 0;
        for (let i = 0; i < parts.length; i++) {
            const part = parts[i];
            const fingerprint = await observeRange(op, pinned, part, expected && (pinned.parts ? expected[i] : expected), size => {
                bytes += size; if (bytes > SNAPSHOT_BYTES) fail("input.estimated-bytes");
            });
            part.fingerprint = fingerprint;
        }
        return pinned.fingerprint;
    }
    function correspondenceMeta(snapshot) {
        if (!snapshot || !boundedText(snapshot.worksheetId, 1024) || !boundedText(snapshot.worksheetName, 256) ||
            !integer(snapshot.rowCount, 1048576) || !integer(snapshot.columnCount, MAX_CORRESPONDENCE_COLUMNS) ||
            !integer(snapshot.startRow, 1048576) || !integer(snapshot.startColumn, 16384) ||
            snapshot.startRow + snapshot.rowCount - 1 > 1048576 ||
            snapshot.startColumn + snapshot.columnCount - 1 > 16384 ||
            snapshot.rowCount * snapshot.columnCount > MAX_CORRESPONDENCE_POSITIONS) fail("input.invalid-reference");
        return { worksheetId: snapshot.worksheetId, worksheetName: snapshot.worksheetName, startRow: snapshot.startRow,
            startColumn: snapshot.startColumn, rowCount: snapshot.rowCount, columnCount: snapshot.columnCount };
    }
    function checkCorrespondenceCapture(metadata) {
        const pinned = source, old = pinned?.meta;
        if (!pinned?.correspondenceCapture || !old || document() !== pinned.document) return "user.document-changed";
        if (pinned.epoch !== epoch) return "input.preview-stale";
        if (!metadata || metadata.worksheetId !== old.worksheetId || metadata.worksheetName !== old.worksheetName ||
            metadata.startRow < old.startRow || metadata.startRow + metadata.rowCount > old.startRow + old.rowCount ||
            metadata.startColumn !== old.startColumn || metadata.columnCount !== old.columnCount) return "input.invalid-reference";
        return "workbook.ok";
    }
    async function beginCorrespondenceCapture(snapshot, handle) {
        return guarded(async op => {
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID)
                fail("office.unsupported-api");
            const m = correspondenceMeta(snapshot);
            const reference = ranges.verify(handle, m, true);
            const pinned = { epoch, document: document(), token: token(), reference, meta: m, correspondenceCapture: true };
            if (!pinned.document) fail("user.document-changed");
            source = pinned;
            try {
                await watch(op, pinned);
                return { code: "workbook.ok" };
            } catch (error) {
                invalidate();
                await detach();
                throw error;
            }
        });
    }
    function correspondenceCover(m, tiles) {
        if (!Array.isArray(tiles) || !integer(tiles.length, MAX_CORRESPONDENCE_TILES)) fail("input.invalid-reference");
        let nextRow = m.startRow;
        const lastRow = nextRow + m.rowCount;
        const cover = tiles.map(tile => {
            if (!tile || tile.startRow !== nextRow || tile.startColumn !== m.startColumn || tile.columnCount !== m.columnCount ||
                !integer(tile.rowCount, Math.floor(CHUNK / m.columnCount)) || nextRow + tile.rowCount > lastRow ||
                typeof tile.digest !== "string" || !/^[0-9a-f]{64}$/.test(tile.digest)) fail("input.invalid-reference");
            const result = { startRow: nextRow, endRow: nextRow + tile.rowCount - 1, startColumn: m.startColumn,
                endColumn: m.startColumn + m.columnCount - 1, rowCount: tile.rowCount, digest: tile.digest };
            nextRow += tile.rowCount;
            return result;
        });
        if (nextRow !== lastRow) fail("input.invalid-reference");
        return cover;
    }
    async function observeCorrespondence(op, pinned) {
        checkpoint(op, pinned);
        await ranges.checkNormalization(pinned.reference);
        const m = pinned.meta;
        for (const bounds of pinned.correspondenceTiles) {
            const digest = await scope.Excel.run(async context => {
                checkpoint(op, pinned);
                const selection = loadSelection(context);
                const tile = context.workbook.worksheets.getItem(m.worksheetId).getRange(area(bounds));
                tile.load("rowIndex,columnIndex,rowCount,columnCount,values,valueTypes,numberFormat,formulas");
                tile.worksheet.load("id,name");
                await context.sync(); checkpoint(op, pinned);
                pinned.selection ??= meta(selection);
                const actual = meta(tile);
                if (!equal(meta(selection), pinned.selection) || actual.worksheetId !== m.worksheetId || actual.worksheetName !== m.worksheetName ||
                    actual.startRow !== bounds.startRow || actual.startColumn !== bounds.startColumn ||
                    actual.rowCount !== bounds.rowCount || actual.columnCount !== m.columnCount) fail("input.preview-stale");
                return correspondenceTileWitness(scope, tile, bounds.rowCount, m.columnCount);
            });
            checkpoint(op, pinned);
            if (digest !== bounds.digest) fail("input.preview-stale");
        }
    }
    async function pinCorrespondenceSource(snapshot, handle, tiles, callback) {
        return guarded(async op => {
            const m = correspondenceMeta(snapshot);
            const pinned = source;
            const code = checkCorrespondenceCapture(m);
            if (code !== "workbook.ok") fail(code);
            if (!equal(m, pinned.meta) || ranges.verify(handle, m, true) !== pinned.reference) fail("input.preview-stale");
            try {
                pinned.correspondenceTiles = correspondenceCover(m, tiles);
                await observeCorrespondence(op, pinned);
                pinned.workbookDisplayName = await sourceWorkbookDisplayName(op, pinned);
                checkpoint(op, pinned);
                pinned.correspondenceCapture = false;
                pinned.callback = callback;
                return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token,
                    workbookIdentity: workbookIdentity(pinned.document), workbookDisplayName: pinned.workbookDisplayName };
            } catch (error) {
                invalidate();
                await detach();
                throw error;
            }
        });
    }
    // Load each selected measurement of a common physical row in the same sync.
    // The source watch guards one epoch across the bounded batches.
    async function observePaired(op, pinned, capture = false) {
        const parts = pinned.parts;
        const first = Math.min(...parts.map(p => p.meta.startRow));
        const last = Math.max(...parts.map(p => p.meta.startRow + p.meta.rowCount - 1));
        const chunkRows = Math.max(1, Math.floor(CHUNK / Math.max(2, parts.reduce((width, part) => width + part.meta.columnCount, 0))));
        const rows = parts.map(p => new Array(p.meta.rowCount));
        const fingerprints = parts.map(() => []);
        let bytes = 0;
        for (const part of parts) {
            checkpoint(op, pinned);
            await ranges.checkNormalization(part.reference);
        }
        for (let row = first; row <= last; row += chunkRows) {
            await scope.Excel.run(async context => {
                checkpoint(op, pinned);
                const selection = loadSelection(context);
                const tiles = parts.map(({ meta: m }) => {
                    const startRow = Math.max(m.startRow, row);
                    const endRow = Math.min(m.startRow + m.rowCount - 1, row + chunkRows - 1);
                    if (endRow < startRow) return null;
                    const tile = context.workbook.worksheets.getItem(m.worksheetId).getRange(
                        area({ startRow, endRow, startColumn: m.startColumn, endColumn: m.startColumn + m.columnCount - 1 }));
                    tile.load("values,valueTypes,numberFormat,formulas");
                    tile.worksheet.load("id,name");
                    return { tile, startRow, endRow };
                });
                await context.sync(); checkpoint(op, pinned);
                pinned.selection ??= meta(selection);
                if (!equal(meta(selection), pinned.selection)) fail("user.document-changed");
                tiles.forEach((entry, index) => {
                    if (!entry) return;
                    const { tile, startRow, endRow } = entry, m = parts[index].meta;
                    if (tile.worksheet.id !== m.worksheetId || tile.worksheet.name !== m.worksheetName) fail("user.document-changed");
                    const height = endRow - startRow + 1;
                    for (const matrix of [tile.values, tile.valueTypes, tile.numberFormat, tile.formulas])
                        if (!Array.isArray(matrix) || matrix.length !== height || matrix.some(cells => !Array.isArray(cells) || cells.length !== m.columnCount))
                            fail("host.invalid-response");
                    for (let y = 0; y < height; y++) {
                        const selectedRow = capture ? [] : null;
                        for (let x = 0; x < m.columnCount; x++) {
                            const raw = tile.values[y][x];
                            const [kind, numberValue, textValue, booleanValue, numberFormat] =
                                scalar(raw, tile.valueTypes[y][x], tile.numberFormat[y][x]);
                            const formula = tile.formulas[y][x];
                            if ((kind === 0 && raw !== null && raw !== "") || typeof textValue !== "string" || textValue.length > 32767 || typeof booleanValue !== "boolean" ||
                                numberFormat.length > 32767 || (typeof formula === "string" && formula.length > 32767) ||
                                !(formula === null || typeof formula === "string" || typeof formula === "boolean" || Number.isFinite(formula))) fail("host.invalid-response");
                            bytes += 1024 + 2 * (textValue.length + numberFormat.length + (typeof formula === "string" ? formula.length : 0));
                            if (bytes > SNAPSHOT_BYTES) fail("input.estimated-bytes");
                            const negativeZero = kind === 1 && Object.is(numberValue, -0);
                            fingerprints[index].push([kind, numberValue, negativeZero, textValue, booleanValue, numberFormat, formula, Object.is(formula, -0)]);
                            if (selectedRow) selectedRow.push({ kind, numberValue, negativeZero, textValue, booleanValue, numberFormat, nativeErrorCode: "" });
                        }
                        if (selectedRow) rows[index][startRow - m.startRow + y] = selectedRow;
                    }
                });
            });
        }
        parts.forEach((part, index) => {
            if (fingerprints[index].length !== part.meta.rowCount * part.meta.columnCount) fail("host.invalid-response");
            const fingerprint = JSON.stringify(fingerprints[index]);
            if (!capture && fingerprint !== part.fingerprint) fail("user.document-changed");
            if (capture) part.fingerprint = fingerprint;
        });
        checkpoint(op, pinned);
        if (capture) return parts.map((part, index) => ({ metadata: { ...part.meta, address: area({
            startRow: part.meta.startRow, endRow: part.meta.startRow + part.meta.rowCount - 1,
            startColumn: part.meta.startColumn, endColumn: part.meta.startColumn + part.meta.columnCount - 1 }) }, rows: rows[index] }));
    }
    async function observeRange(op, pinned, part, expected, addBytes) {
        checkpoint(op, pinned);
        await ranges.checkNormalization(part.reference);
        checkpoint(op, pinned);
        const fingerprints = [];
        const m = part.meta;
        for (let r = 0; r < m.rowCount;) {
            const height = Math.min(m.rowCount - r, Math.max(1, Math.floor(CHUNK / m.columnCount)));
            for (let c = 0; c < m.columnCount; c += CHUNK) {
                const actual = [], formulas = [];
                let formulaBytes = 0;
                const width = Math.min(CHUNK, m.columnCount - c);
                await scope.Excel.run(async context => {
                    checkpoint(op, pinned);
                    const selection = loadSelection(context);
                    const b = { startRow: m.startRow + r, endRow: m.startRow + r + height - 1, startColumn: m.startColumn + c, endColumn: m.startColumn + c + width - 1 };
                    const tile = context.workbook.worksheets.getItem(m.worksheetId).getRange(area(b));
                    tile.load("values,valueTypes,numberFormat,formulas"); tile.worksheet.load("id,name");
                    await context.sync(); checkpoint(op, pinned);
                    pinned.selection ??= meta(selection);
                    if (!equal(meta(selection), pinned.selection) || tile.worksheet.id !== m.worksheetId || tile.worksheet.name !== m.worksheetName) fail("user.document-changed");
                    for (const matrix of [tile.values, tile.valueTypes, tile.numberFormat, tile.formulas])
                        if (!Array.isArray(matrix) || matrix.length !== height || matrix.some(row => !Array.isArray(row) || row.length !== width)) fail("host.invalid-response");
                    for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) {
                        const index = (r + y) * m.columnCount + c + x;
                        const value = scalar(tile.values[y][x], tile.valueTypes[y][x], tile.numberFormat[y][x]);
                        if (expected && (!equal(value, expected[index]) || !Object.is(value[1], expected[index][1])))
                            fail("user.document-changed");
                        actual.push([...value, Object.is(value[1], -0)]);
                        const formula = tile.formulas[y][x];
                        formulas.push([formula, Object.is(formula, -0)]);
                        const formulaSize = typeof formula === "string" ? 2 * formula.length : 16;
                        formulaBytes += formulaSize;
                        if (formulaBytes > SNAPSHOT_BYTES) fail("input.estimated-bytes");
                        // Keep the compatibility composite's combined source verification budget.
                        const legacyFormulaBytes = pinned.legacyComposite && typeof formula === "string" ? 4 * formula.length : 0;
                        addBytes(SNAPSHOT_CELL_BYTES + 2 * (value[2].length + value[4].length) + legacyFormulaBytes);
                    }
                });
                const fingerprint = await fragmentDigest(JSON.stringify([actual, formulas]));
                checkpoint(op, pinned);
                if (part.fingerprint && fingerprint !== part.fingerprint[fingerprints.length]) fail("user.document-changed");
                fingerprints.push(fingerprint);
            }
            r += height;
        }
        if (part.fingerprint && fingerprints.length !== part.fingerprint.length) fail("user.document-changed");
        return fingerprints;
    }
    async function pinSource(snapshot, callback = null, referenceHandle = null) {
        return guarded(async op => {
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            const reference = referenceHandle ? ranges.verify(referenceHandle, snapshot, true) : null;
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID) fail("office.unsupported-api");
            if (!snapshot || !integer(snapshot.rowCount, MAX_SNAPSHOT_CELLS) || !integer(snapshot.columnCount, 16384) ||
                snapshot.rowCount * snapshot.columnCount > MAX_SNAPSHOT_CELLS ||
                !Array.isArray(snapshot.rows) || snapshot.rows.length !== snapshot.rowCount ||
                snapshot.rows.some(row => !Array.isArray(row) || row.length !== snapshot.columnCount) || !boundedText(snapshot.worksheetId, 1024) || !boundedText(snapshot.worksheetName, 256)) fail("user.input-invalid");
            const pinned = { epoch, document: document(), token: token(), callback, reference, meta: {
                worksheetId: snapshot.worksheetId, worksheetName: snapshot.worksheetName, startRow: snapshot.startRow,
                startColumn: snapshot.startColumn, rowCount: snapshot.rowCount, columnCount: snapshot.columnCount } };
            if (!pinned.document) fail("user.document-changed");
            source = pinned;
            await watch(op, pinned);
            const expected = snapshot.rows.flatMap(row => row.map(c => [c.kind, c.numberValue, c.textValue, c.booleanValue, c.numberFormat]));
            pinned.fingerprint = await observe(op, pinned, expected);
            pinned.workbookDisplayName = await sourceWorkbookDisplayName(op, pinned);
            checkpoint(op, pinned);
            ranges.bind(pinned.token, reference?.meta ?? pinned.meta, reference);
            return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token,
                workbookDisplayName: pinned.workbookDisplayName };
        });
    }
    // Checks document-object continuity without opening an Excel batch or reading a range.
    async function scalarWorkbookContext() {
        return guarded(() => ({ code: "workbook.ok", documentIdentity: workbookIdentity(document()) }));
    }
    // Entered values have no input bounds. A scalar result binds this placement only when inspecting output.
    async function pinEnteredPlacement(callback, expectedDocument = null) {
        return guarded(async op => {
            const current = expectedDocument === null ? null : document();
            if (expectedDocument !== null && workbookIdentity(current) !== expectedDocument) fail("user.document-changed");
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID)
                fail("office.unsupported-api");
            const pinned = { epoch, document: current ?? document(), token: token(), callback, scalarPlacement: expectedDocument !== null };
            if (!pinned.document) fail("user.document-changed");
            source = pinned;
            try {
                await watch(op, pinned);
                await scope.Excel.run(async context => {
                    checkpoint(op, pinned);
                    const sheet = loadActiveSheet(context);
                    await context.sync(); checkpoint(op, pinned);
                    if (!boundedText(sheet.id, 1024) || !boundedText(sheet.name, 31)) fail("host.invalid-response");
                    pinned.entered = { worksheetId: sheet.id, worksheetName: sheet.name };
                    pinned.activeSheet = pinned.entered;
                });
                return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token, ...pinned.entered };
            } catch (error) {
                invalidate();
                await detach();
                throw error;
            }
        });
    }
    async function pinSources(sources, callback = null, independent = false, regression = false, worksheetPrefix = false, linear = false, graphics = false) {
        return guarded(async op => {
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID) fail("office.unsupported-api");
            if (!Array.isArray(sources) || (worksheetPrefix ? sources.length < 1 || sources.length > (graphics ? 64 : linear ? 65 : 5) : sources.length !== 2))
                fail("input.invalid-reference");
            const parts = sources.map(({ snapshot: s, handle }) => {
                if (!s || ((regression || worksheetPrefix) ? !integer(s.columnCount, 16384) : s.columnCount !== 1) ||
                    !integer(s.rowCount, (regression || worksheetPrefix) ? MAX_SNAPSHOT_CELLS : MAX) || !integer(s.startRow, 1048576) ||
                    !integer(s.startColumn, 16384) || s.startRow + s.rowCount - 1 > 1048576 ||
                    s.startColumn + s.columnCount - 1 > 16384 ||
                    !boundedText(s.worksheetId, 1024) || !boundedText(s.worksheetName, 256) ||
                    !Array.isArray(s.rows) || s.rows.length !== s.rowCount || s.rows.some(r => !Array.isArray(r) || r.length !== s.columnCount)) fail("input.invalid-reference");
                const reference = regression && !handle ? null : ranges.verify(handle, s, regression || worksheetPrefix, graphics);
                return { reference, meta: { worksheetId: s.worksheetId, worksheetName: s.worksheetName, startRow: s.startRow,
                    startColumn: s.startColumn, rowCount: s.rowCount, columnCount: s.columnCount } };
            });
            const [a, b] = parts.map(p => p.meta);
            if (graphics && parts.some(({ meta: m }, index) => m.worksheetId !== a.worksheetId ||
                m.worksheetName !== a.worksheetName || parts.slice(0, index).some(({ meta: other }) =>
                    m.startRow < other.startRow + other.rowCount && other.startRow < m.startRow + m.rowCount &&
                    m.startColumn < other.startColumn + other.columnCount && other.startColumn < m.startColumn + m.columnCount)))
                fail("input.invalid-reference");
            if (!graphics && !linear && parts.length === 5 && (new Set(parts.map(p => p.meta.startColumn)).size !== 5 ||
                parts.some(({ meta: m }) => m.columnCount !== 1 || m.worksheetId !== a.worksheetId ||
                    m.worksheetName !== a.worksheetName || m.startRow !== a.startRow || m.rowCount !== a.rowCount)))
                fail("input.long-alignment");
            if (!independent && (a.worksheetId !== b.worksheetId || a.worksheetName !== b.worksheetName || a.startColumn === b.startColumn ||
                Math.max(a.startRow, b.startRow) > Math.min(a.startRow + a.rowCount - 1, b.startRow + b.rowCount - 1))) fail("input.long-alignment");
            if (regression && (b.rowCount > 513 || b.rowCount * b.columnCount > 8192)) fail("input.range-cells");
            if (parts.reduce((count, part) => count + part.meta.rowCount * part.meta.columnCount, 0) > ((regression || worksheetPrefix) ? MAX_SNAPSHOT_CELLS : MAX)) fail("input.total-cells");
            const pinned = { epoch, document: document(), token: token(), callback, parts, meta: a,
                legacyComposite: !regression && !worksheetPrefix };
            if (!pinned.document) fail("user.document-changed");
            source = pinned; await watch(op, pinned);
            const expected = sources.map(({ snapshot: s }) => s.rows.flatMap(row =>
                row.map(c => [c.kind, c.numberValue, c.textValue, c.booleanValue, c.numberFormat])));
            await observe(op, pinned, expected);
            if (worksheetPrefix) pinned.workbookDisplayName = await sourceWorkbookDisplayName(op, pinned);
            checkpoint(op, pinned);
            if (regression) ranges.bind(pinned.token, parts[0].reference?.meta ?? a, parts[0].reference);
            return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token, workbookIdentity: workbookIdentity(pinned.document),
                ...(worksheetPrefix && { workbookDisplayName: pinned.workbookDisplayName }) };
        });
    }
    async function readPhysicalSources(sources, callback, shape) {
        return guarded(async op => {
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID) fail("office.unsupported-api");
            const rectangle = shape === "icc";
            if (!Array.isArray(sources) || (rectangle ? sources.length !== 1
                : sources.length !== 2 && !(shape === "agreement-pairs" && [3, 4].includes(sources.length)))) fail("input.invalid-reference");
            const parts = sources.map(item => {
                const ref = item?.reference;
                if (!ref || (rectangle ? !integer(ref.columnCount, MAX) : ref.columnCount !== 1) ||
                    ref.addressDialect !== 1 || ref.workbookId || ref.workbookName ||
                    !boundedText(item.handle, 256) || !integer(ref.rowCount, MAX) || !integer(ref.startRow, 1048576) ||
                    !integer(ref.startColumn, 16384) || ref.startRow + ref.rowCount - 1 > 1048576 || ref.startColumn + ref.columnCount - 1 > 16384 ||
                    !boundedText(ref.worksheetId, 1024) || !boundedText(ref.worksheetName, 256) ||
                    ref.address !== area({ startRow: ref.startRow, endRow: ref.startRow + ref.rowCount - 1,
                        startColumn: ref.startColumn, endColumn: ref.startColumn + ref.columnCount - 1 })) fail("input.invalid-reference");
                const reference = ranges.verify(item.handle, ref);
                return { reference, meta: { ...reference.meta } };
            });
            const metadata = parts.map(part => part.meta), first = metadata[0];
            // Pointwise SD coverage is checked against admitted X/Y rows in Common.
            const overlap = shape === "agreement-pairs" && metadata.length === 4 ? metadata.slice(0, 2) : metadata;
            if (!rectangle && (metadata.some(part => part.worksheetId !== first.worksheetId || part.worksheetName !== first.worksheetName) ||
                new Set(metadata.map(part => part.startColumn)).size !== metadata.length ||
                Math.max(...overlap.map(part => part.startRow)) > Math.min(...overlap.map(part => part.startRow + part.rowCount - 1))))
                fail("input.paired-alignment");
            if (metadata.reduce((cells, part) => cells + part.rowCount * part.columnCount, 0) > MAX) fail("input.total-cells");
            const pinned = { epoch, document: document(), token: token(), callback, parts, meta: first, paired: true };
            if (!pinned.document) fail("user.document-changed");
            source = pinned;
            try {
                await watch(op, pinned);
                const snapshots = await observePaired(op, pinned, true);
                return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token,
                    workbookIdentity: workbookIdentity(pinned.document), parts: snapshots };
            } catch (error) {
                invalidate();
                await detach();
                throw error;
            }
        });
    }
    async function checkSource(id) {
        return guarded(async op => {
            const pinned = source;
            if (ranges.armed || pinned?.token !== id) fail("user.document-changed");
            await observe(op, pinned);
            return { code: "workbook.ok" };
        });
    }
    async function probeCharts(id, destination, sheetId) {
        return guarded(async op => {
            const pinned = source;
            if (ranges.armed || pinned?.token !== id) fail("user.document-changed");
            if (![0, 1].includes(destination)) fail("output.destination-unsupported");
            checkpoint(op, pinned);
            return scope.Excel.run(async context => {
                const sheets = context.workbook.worksheets;
                const sheet = destination === 1 ? sheets.getActiveWorksheet() : sheets.getItem(sheetId);
                sheet.load("id");
                await context.sync();
                checkpoint(op, pinned);
                if (destination === 0 && sheet.id !== sheetId) fail("user.document-changed");
                return worksheetChartProbe(scope, sheet);
            });
        });
    }
    function checkChartRoutes(sheet, plots) {
        for (const plot of plots) {
            if (plot.renderer == null) continue;
            const observation = worksheetChartProbe(scope, sheet);
            if (observation.platform !== plot.chartProbe.platform) fail("output.consent-stale");
            if (isPortableNative(plot)) {
                if (!observation.native) chartFailure("output.chart-native-unavailable", plot);
                if (plot.renderer === "office.columns" && !observation.columns)
                    chartFailure(plot.scatter.columns.type === "BarClustered"
                        ? "output.chart-bars-unavailable" : "output.chart-columns-unavailable", plot);
                if (plot.scatter.showLegend && plot.scatter.series.some(series => !series.legend) && !observation.legendEntries)
                    chartFailure("output.chart-legend-unavailable", plot);
            }
            if (plot.renderer === "office.png" && !observation.image)
                chartFailure("output.chart-image-unsupported", plot);
        }
    }
    const plotBounds = range => {
        const { left, top, width, height } = range;
        if (![left, top, width, height].every(Number.isFinite) || left < 0 || top < 0 || width <= 0 || height <= 0)
            fail("output.target-invalid");
        return { left, top, width, height };
    };
    const overlapsDrawing = (a, b) => a.left < b.left + b.width && b.left < a.left + a.width
        && a.top < b.top + b.height && b.top < a.top + a.height;
    function inspectRange(sheet, bounds, geometry = false) {
        const range = sheet.getRange(area(bounds));
        range.load("values,formulas,valueTypes,numberFormat,hasSpill");
        if (geometry) range.load(plotProperties);
        const merged = range.getMergedAreasOrNullObject();
        const tables = range.getTables(false); tables.load("items/id");
        const pivots = range.getPivotTables(false); pivots.load("items/id");
        const formulaAreas = range.getSpecialCellsOrNullObject("Formulas");
        return { range, merged, tables, pivots, formulaAreas, bounds };
    }
    const obstructed = item => item.merged.isNullObject !== true || item.range.hasSpill !== false ||
        item.tables.items.length > 0 || item.pivots.items.length > 0;
    const containsValues = range => range.valueTypes.some(row => row.some(type => type !== "Empty"));
    function containsFormulas(item) {
        if (typeof item.formulaAreas.isNullObject !== "boolean") fail("output.occupancy-unverified");
        return !item.formulaAreas.isNullObject;
    }
    function occupiedCells(items) {
        return items.flatMap(({ range, bounds, formulaAreas }) =>
            range.valueTypes.flatMap((line, r) => line.flatMap((type, c) => {
                const row = bounds.startRow + r, col = bounds.startColumn + c;
                const found = formulaAreas.isNullObject === false && formulaAreas.areas.items.some(part =>
                    row > part.rowIndex && row <= part.rowIndex + part.rowCount &&
                    col > part.columnIndex && col <= part.columnIndex + part.columnCount);
                return type === "Empty" && !found ? [] : [{
                    address: `${column(col)}${row}`,
                    value: type === "Empty" ? null : String(range.values[r][c]),
                    formula: found ? String(range.formulas[r][c]) : null
                }];
            })));
    }
    function outputSources(pinned, sheetId) {
        return (pinned.entered ? [] : pinned.parts || [pinned]).flatMap(part => {
            const m = part.reference?.original ?? part.meta;
            return m.worksheetId !== sheetId ? [] : [{ startRow: m.startRow, startColumn: m.startColumn,
                endRow: m.startRow + m.rowCount - 1, endColumn: m.startColumn + m.columnCount - 1 }];
        });
    }
    function backingProposals(sheet, plan, plots, plotBoxes) {
        let row = Math.max(...plan.tables.map(table => table.bounds.endRow), ...plotBoxes.map(bounds => bounds.endRow)) + 2;
        let remaining = plots[0]?.helperAllowance ?? Infinity;
        const budgetMisses = new Set(), nativeAttempts = new Set();
        const proposals = plots.map(plot => {
            if (!canWriteNativeChart(scope, sheet, plot)) return null;
            nativeAttempts.add(plot.artifactId);
            const proposal = nativeBacking(plot, row, plan.target.startColumn, plan);
            if (proposal?.bounds) {
                const count = proposal.values.length * proposal.values[0].length;
                if (count > remaining) {
                    budgetMisses.add(plot.artifactId);
                    return null;
                }
                remaining -= count;
                row = proposal.bounds.endRow + 2;
            }
            return proposal;
        });
        return { proposals, budgetMisses, nativeAttempts };
    }
    function worksheetDrawings(sheet) {
        if (!Array.isArray(sheet.shapes.items) || !Array.isArray(sheet.charts.items)) fail("output.occupancy-unverified");
        return [...sheet.shapes.items, ...sheet.charts.items].map(plotBounds);
    }
    const overlapsAnyDrawing = (anchor, drawings) => drawings.some(drawing => overlapsDrawing(anchor, drawing));
    function chartFailure(why, plot) {
        if (!requiresRouteReview(plot)) fail(why === "output.chart-helper-budget" ? "output.chart-backing-unavailable" : why);
        throw Object.assign(new Error(), { safeCode: why, chartArtifactId: plot.artifactId });
    }
    function checkChartBacking(sheet, plots, backing, budgetMisses, nativeAttempts) {
        for (let i = 0; i < plots.length; i++) {
            const plot = plots[i];
            if (backing[i]) continue;
            if (isPortableNative(plot) || requiresRouteReview(plot) && nativeAttempts.has(plot.artifactId))
                chartFailure(budgetMisses.has(plot.artifactId) ? "output.chart-helper-budget" : "output.chart-backing-unavailable", plot);
            if (!requiresRouteReview(plot)) continue;
            if (plot.scatter && !plot.legacyImageOnly)
                chartFailure("output.chart-native-unavailable", plot);
            if (!plot.allowStaticImage) chartFailure("output.chart-image-disabled", plot);
            if (!worksheetChartProbe(scope, sheet).image) chartFailure("output.chart-image-unsupported", plot);
        }
    }
    async function inspect(context, op, pinned, plan, intent, plots) {
        checkpoint(op, pinned);
        if (intent.workbookIdentity !== pinned.token) fail("user.document-changed");
        const readWrite = scope.Office?.DocumentMode?.ReadWrite;
        if (typeof readWrite !== "string" || document()?.mode !== readWrite) fail("output.target-unwritable");
        const book = context.workbook, sheets = book.worksheets;
        const selected = pinned.entered ? loadActiveSheet(context) : loadSelection(context);
        const entered = pinned.entered ? loadEnteredSheet(context, pinned) : null;
        book.protection.load("protected"); sheets.load("items/id,items/name");
        await context.sync(); checkpoint(op, pinned);
        if (entered) {
            checkEnteredWorksheet(entered, pinned.entered);
            checkEnteredWorksheet(selected, pinned.activeSheet);
        } else if (!equal(meta(selected), pinned.selection)) fail("user.document-changed");
        if (book.protection.protected !== false) fail("output.target-unwritable");
        const matching = sheets.items.filter(s => worksheetNameKey(s.name) === worksheetNameKey(intent.worksheetName));
        const placement = plots[0]?.placement;
        if (intent.destination === 1) {
            if (matching.length) fail("output.sheet-name-collision");
            if (!validWorksheetName(intent.worksheetName) || intent.worksheetIdentity !== null) fail("output.target-invalid");
            const facts = { state: 0, occupiedRegionIds: [], hasValues: false, hasFormulas: false, fingerprint: "new-sheet" };
            if (placement == null) return facts;
            const plotBoxes = newWorksheetPlotBoxes(plan, plots);
            const impossible = plotBoxes.findIndex(bounds => bounds === null);
            if (impossible !== -1) chartFailure("output.chart-placement-unavailable", plots[impossible]);
            const capabilitySheet = sheets.getActiveWorksheet();
            checkChartRoutes(capabilitySheet, plots);
            const { proposals: backing, budgetMisses, nativeAttempts } = backingProposals(capabilitySheet, plan, plots, plotBoxes);
            checkChartBacking(capabilitySheet, plots, backing, budgetMisses, nativeAttempts);
            return { ...facts, plotBoxes, backing };
        }
        const match = matching.find(s => s.id === intent.worksheetIdentity);
        if (!match || match.name !== intent.worksheetName) fail("user.document-changed");
        const sheet = sheets.getItem(match.id); sheet.protection.load("protected");
        checkChartRoutes(sheet, plots);
        const sourceBoxes = outputSources(pinned, match.id);
        const overlapsSource = bounds => sourceBoxes.some(sourceBounds => intersects(bounds, sourceBounds));
        const inspectedRegions = placement == null ? intent.regions : intent.regions.slice(0, plan.tables.length);
        if (inspectedRegions.some(region => overlapsSource(region.bounds))) fail("output.target-invalid");
        const extended = tileOutputTables(plan, plots);
        const tableCount = extended ? 0 : plan.tables.length;
        const regions = extended ? inspectedRegions.slice(plan.tables.length) : inspectedRegions;
        const ranges = regions.map((region, index) => inspectRange(sheet, region.bounds, index >= tableCount || placement != null));
        const viewport = placement === 0 && getWorksheetViewport ? await getWorksheetViewport(context, sheet) : null;
        const viewportVerified = viewport && Number.isFinite(viewport.left) && Number.isFinite(viewport.right) && viewport.right > viewport.left;
        const rightLane = placement === 1 || viewportVerified ? measurePlotLane(sheet, plan, plots, true, viewport) : null;
        const belowLane = placement === 0 || placement === 2 ? measurePlotLane(sheet, plan, plots, false, null) : null;
        if (plots.length) {
            if (typeof sheet.shapes?.load !== "function" || typeof sheet.charts?.load !== "function") fail("office.unsupported-api");
            const drawingProperties = "items/left,items/top,items/width,items/height";
            sheet.shapes.load(drawingProperties);
            sheet.charts.load(drawingProperties);
        }
        await context.sync(); checkpoint(op, pinned);
        if (sheet.protection.protected !== false) fail("output.target-unwritable");
        if (ranges.some(r => r.merged.isNullObject !== true)) fail("output.target-merged");
        if (ranges.some(obstructed)) fail("output.target-invalid");
        const drawings = plots.length ? worksheetDrawings(sheet) : [];
        if (placement != null && ranges.some(({ range }) => overlapsAnyDrawing(plotBounds(range), drawings)))
            fail("output.target-invalid");
        const occupiedRegionIds = [];
        let hasValues = false, hasFormulas = false, occupancy = [], fingerprint;
        if (extended) {
            const fingerprints = [];
            for (const table of plan.tables) {
                let occupied = false;
                for (const tile of outputTiles(table)) {
                    const item = inspectRange(sheet, tile.bounds, placement != null);
                    await context.sync(); checkpoint(op, pinned);
                    if (item.merged.isNullObject !== true) fail("output.target-merged");
                    if (obstructed(item)) fail("output.target-invalid");
                    if (placement != null && overlapsAnyDrawing(plotBounds(item.range), drawings)) fail("output.target-invalid");
                    const values = containsValues(item.range), formulas = containsFormulas(item);
                    if (formulas) {
                        item.formulaAreas.areas.load("items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
                        await context.sync(); checkpoint(op, pinned);
                    }
                    hasValues ||= values; hasFormulas ||= formulas; occupied ||= values || formulas;
                    if (occupancy.length < 20) occupancy.push(...occupiedCells([item]).slice(0, 20 - occupancy.length));
                    fingerprints.push(await fragmentDigest(JSON.stringify([tile.bounds, item.range.values, item.range.formulas,
                        item.range.valueTypes, item.range.numberFormat])));
                    checkpoint(op, pinned);
                }
                if (occupied) occupiedRegionIds.push(table.artifactId);
            }
            for (const item of ranges) {
                if (containsValues(item.range) || containsFormulas(item)) fail("output.target-invalid");
                fingerprints.push(await fragmentDigest(JSON.stringify([item.bounds, item.range.values, item.range.formulas,
                    item.range.valueTypes, item.range.numberFormat])));
                checkpoint(op, pinned);
            }
            fingerprint = fingerprints;
        }
        else {
            for (let i = 0; i < ranges.length; i++) {
                const values = containsValues(ranges[i].range);
                const formulas = containsFormulas(ranges[i]);
                if (i >= tableCount && (values || formulas)) fail("output.target-invalid");
                hasValues ||= values; hasFormulas ||= formulas;
                if (values || formulas) occupiedRegionIds.push(plan.tables[i].artifactId);
            }
            const tableRanges = ranges.slice(0, tableCount);
            if (hasFormulas) {
                for (const { formulaAreas } of tableRanges.filter(containsFormulas))
                    formulaAreas.areas.load("items/rowIndex,items/columnIndex,items/rowCount,items/columnCount");
                await context.sync(); checkpoint(op, pinned);
            }
            occupancy = occupiedCells(tableRanges);
            fingerprint = JSON.stringify(ranges.map(r => [r.range.values, r.range.formulas, r.range.valueTypes, r.range.numberFormat]));
        }
        const facts = { state: occupiedRegionIds.length ? 1 : 0, occupiedRegionIds, hasValues, hasFormulas,
            occupiedCells: occupancy, fingerprint
        };
        if (placement == null) {
            const anchoredPlots = ranges.slice(tableCount).map(item => plotBounds(item.range));
            if (anchoredPlots.some(anchor => overlapsAnyDrawing(anchor, drawings))) fail("output.target-invalid");
            return anchoredPlots.length ? { ...facts, anchoredPlots } : facts;
        }
        let layout = null;
        let blockedIndex = -1;
        for (const readLane of [rightLane, belowLane]) {
            const measured = readLane?.();
            if (!measured) continue;
            const { layout: candidate, failedIndex } = measured;
            const drawingConflict = candidate.findIndex(({ bounds, points }) =>
                overlapsSource(bounds) || overlapsAnyDrawing(points, drawings));
            // Check the measured prefix before attributing a later failure to its plot.
            const prefix = drawingConflict < 0 ? candidate : candidate.slice(0, drawingConflict);
            const plotRanges = prefix.map(({ bounds }) => inspectRange(sheet, bounds, true));
            if (plotRanges.length) { await context.sync(); checkpoint(op, pinned); }
            const occupied = plotRanges.findIndex(item => obstructed(item) || containsValues(item.range) || containsFormulas(item));
            const failure = occupied >= 0 ? occupied : drawingConflict >= 0 ? drawingConflict : failedIndex;
            if (failure !== null) {
                // Both Auto lanes get a chance. If neither fits, replan from the longest verified prefix.
                blockedIndex = Math.max(blockedIndex, failure);
                continue;
            }
            layout = prefix.map((item, index) => ({ ...item, guardPoints: plotBounds(plotRanges[index].range) }));
            break;
        }
        if (!layout) {
            if (blockedIndex >= 0) chartFailure("output.chart-placement-unavailable", plots[blockedIndex]);
            fail("output.chart-placement-unavailable");
        }
        const plotBoxes = layout.map(item => item.bounds);
        const { proposals: proposed, budgetMisses, nativeAttempts } = backingProposals(sheet, plan, plots, plotBoxes);
        const backingRanges = proposed.map(proposal => proposal?.bounds && !overlapsSource(proposal.bounds) && inspectRange(sheet, proposal.bounds, true));
        if (backingRanges.some(Boolean)) { await context.sync(); checkpoint(op, pinned); }
        const backing = backingRanges.map((item, index) => {
            const proposal = proposed[index];
            if (proposal && !proposal.bounds) return proposal;
            return item && !obstructed(item) && !containsValues(item.range) &&
                !containsFormulas(item) && !overlapsAnyDrawing(plotBounds(item.range), drawings) ? proposal : null;
        });
        checkChartBacking(sheet, plots, backing, budgetMisses, nativeAttempts);
        const guardPoints = layout.map(item => item.guardPoints).concat(backingRanges.flatMap((item, index) =>
            item && backing[index] ? [plotBounds(item.range)] : []));
        return { ...facts, plotBoxes, anchoredPlots: layout.map(item => item.points), backing, guardPoints };
    }
    async function resolveNewWorksheetName(requestedName, id) {
        return guarded(async op => {
            prepared = null;
            const pinned = source;
            if (ranges.armed || pinned?.token !== id) fail("user.document-changed");
            if (!validWorksheetName(requestedName)) fail("output.target-invalid");
            await observe(op, pinned);
            return scope.Excel.run(async context => {
                const sheets = context.workbook.worksheets;
                sheets.load("items/id,items/name"); context.workbook.protection.load("protected");
                await context.sync(); checkpoint(op, pinned);
                if (context.workbook.protection.protected !== false || document()?.mode !== scope.Office?.DocumentMode?.ReadWrite)
                    fail("output.target-unwritable");
                if (!Array.isArray(sheets.items) || sheets.items.some(s => !boundedText(s.id, 1024)) ||
                    new Set(sheets.items.map(s => s.id)).size !== sheets.items.length) fail("output.sheet-name-unavailable");
                const allocation = allocateWorksheetName(requestedName, sheets.items.map(s => s.name));
                if (allocation.warningCode) trace(op, "output.sheet-name-adjusted");
                return { code: "workbook.ok", ...allocation };
            });
        });
    }
    // Keep host-owned, ordered fragments small so consent can retain only their digests.
    function* planParts(plan) {
        const { tables, ...header } = plan;
        yield JSON.stringify(header);
        for (const table of tables) {
            const { cells, ...shape } = table;
            yield JSON.stringify(shape);
            let start = 0, bytes = 0;
            for (let offset = 0; offset < cells.length; offset++) {
                const cell = cells[offset];
                bytes += 512 + 12 * ((cell.value.textValue?.length ?? 0) + cell.numberFormat.length);
                if (offset > start && (bytes > 1024 * 1024 || offset - start >= OUTPUT_TILE_CELLS)) {
                    yield JSON.stringify(cells.slice(start, offset));
                    start = offset;
                    bytes = 512 + 12 * ((cell.value.textValue?.length ?? 0) + cell.numberFormat.length);
                }
            }
            if (start < cells.length) yield JSON.stringify(cells.slice(start));
        }
    }
    async function capturePlan(op, pinned, plan) {
        const result = [];
        for (const part of planParts(plan)) {
            result.push(await fragmentDigest(part));
            checkpoint(op, pinned);
        }
        return result;
    }
    async function samePreparedPlan(op, pinned, expected, plan) {
        let index = 0;
        for (const part of planParts(plan)) {
            if (await fragmentDigest(part) !== expected[index++]) return false;
            checkpoint(op, pinned);
        }
        return index === expected.length;
    }
    function beginOutputPlan(id, method, header, intent, lease, plots, disclosure, consent) {
        if (disposed || busy || outputUpload || !boundedText(id, 64) || !["prepare", "write"].includes(method) ||
            !source || (method === "prepare" && source.token !== lease) ||
            (method === "write" && !prepared) || !Array.isArray(header?.tables) ||
            header.tables.length < 1 || header.tables.length > 64 || header.tableCount !== header.tables.length)
            return { code: "output.rejected" };
        let positions = 0;
        for (const table of header.tables) {
            if (!box(table.bounds) || table.rowCount !== table.bounds.endRow - table.bounds.startRow + 1 ||
                table.columnCount !== table.bounds.endColumn - table.bounds.startColumn + 1)
                return { code: "output.rejected" };
            positions += table.rowCount * table.columnCount;
            table.cells = [];
        }
        if (positions * OUTPUT_CELL_ESTIMATE > MAX_OUTPUT_GRAPH_BYTES) return { code: "output.resource-limit" };
        if (method === "prepare") clearOutput();
        outputUpload = { id, method, header, intent, lease, plots, disclosure, consent, table: 0, offset: 0, bytes: 0,
            pinned: source, revision: outputRevision, started: performance.now() };
        return { code: "workbook.ok" };
    }

    function currentUpload(id) {
        const upload = outputUpload;
        if (upload?.id !== id) return null;
        if (upload.pinned !== source || upload.revision !== outputRevision || performance.now() - upload.started > 120000) {
            outputUpload = null;
            return null;
        }
        return upload;
    }

    function appendOutputPlan(id, ordinal, offset, cells) {
        const upload = currentUpload(id);
        if (!upload) return { code: "output.consent-stale" };
        const table = upload.header.tables[ordinal];
        if (ordinal !== upload.table || offset !== upload.offset || !table ||
            !Array.isArray(cells) || cells.length < 1 || cells.length > OUTPUT_TILE_CELLS ||
            offset + cells.length > table.rowCount * table.columnCount) {
            outputUpload = null;
            return { code: "output.rejected" };
        }
        for (const [partOffset, cell] of cells.entries()) {
            if (cell?.row !== Math.floor((offset + partOffset) / table.columnCount) ||
                cell.column !== (offset + partOffset) % table.columnCount ||
                typeof cell.numberFormat !== "string" || cell.numberFormat.length > 256 ||
                (cell.value?.textValue != null && (typeof cell.value.textValue !== "string" || cell.value.textValue.length > 32767))) {
                outputUpload = null;
                return { code: "output.rejected" };
            }
            upload.bytes += OUTPUT_CELL_ESTIMATE + 2 * (cell.numberFormat.length + (cell.value?.textValue?.length ?? 0));
            if (upload.bytes > MAX_OUTPUT_GRAPH_BYTES) {
                outputUpload = null;
                return { code: "output.resource-limit" };
            }
        }
        table.cells.push(...cells);
        upload.offset += cells.length;
        if (upload.offset === table.rowCount * table.columnCount) {
            upload.table++;
            upload.offset = 0;
        }
        return { code: "workbook.ok" };
    }

    function finishOutputPlan(id, method) {
        const upload = currentUpload(id);
        const rejected = code => method === "write" ? outcome(2, code) : { code };
        if (!upload || method !== upload.method) return rejected("output.consent-stale");
        outputUpload = null;
        if (upload.table !== upload.header.tables.length) return rejected("output.rejected");
        return upload.method === "prepare"
            ? prepareOutput(upload.header, upload.intent, upload.lease, upload.plots, upload.disclosure)
            : execute(upload.header, upload.intent, upload.consent);
    }

    function abortOutputPlan(id) {
        if (outputUpload?.id === id) outputUpload = null;
    }
    function disclosureAddress(plan) {
        const { startRow, startColumn } = plan.tables[0].bounds;
        return area({ startRow, startColumn, endRow: startRow, endColumn: startColumn });
    }
    function noteFeature() {
        return scope.Office?.context?.requirements?.isSetSupported?.("ExcelApi", "1.18") === true;
    }
    async function canAddNote(context, sheet, address) {
        if (!noteFeature() || typeof sheet.notes?.getItemOrNullObject !== "function" || typeof sheet.notes?.add !== "function")
            return false;
        const note = sheet.notes.getItemOrNullObject(address);
        await context.sync();
        return note.isNullObject === true;
    }
    async function publishDisclosure(context, op, bound, sheet, plan) {
        if (!bound.disclosure) return undefined;
        if (!bound.canSaveDisclosure || op.cancelled || op.timedOut || document() !== bound.pinned.document) return false;
        try {
            const address = disclosureAddress(plan);
            if (!await canAddNote(context, sheet, address) || op.cancelled || op.timedOut ||
                document() !== bound.pinned.document) return false;
            sheet.notes.add(sheet.getRange(address), bound.disclosure);
            await mutationSync(context, op, "truncation-note");
            return true;
        } catch { return false; }
    }
    async function prepareOutput(plan, intent, id, plots = [], disclosure = null) {
        const revision = outputRevision;
        return guarded(async op => {
            prepared = null; validateProductionPlan(plan, intent, plots);
            if (disclosure !== null && (typeof disclosure !== "string" || disclosure.length < 1 || disclosure.length > 8192))
                fail("output.rejected");
            plots = plots.map(plot => JSON.parse(JSON.stringify(plot)));
            const pinned = source;
            if (ranges.armed || pinned?.token !== id) fail("user.document-changed");
            const renderedPlots = [];
            // Large supported reports verify each table tile before creating drawings.
            if (!permitsTiledChartReport(plan, plots) && plots.some(plot => plot.artifactScoped === true ||
                plot.renderer != null || plot.artifactId === "plot-regression-weighted-residual-fitted") &&
                exceedsChartTableBatch(plan))
                chartFailure(plots.at(-1)?.artifactScoped ? "output.chart-request-capacity" : "output.chart-placement-unavailable", plots.at(-1));
            if (plots.length && scope.Office?.context?.requirements?.isSetSupported?.("ExcelApi", "1.9") !== true)
                fail("office.unsupported-api");
            await observe(op, pinned);
            let canSaveDisclosure;
            const facts = await scope.Excel.run(async context => {
                const observed = await inspect(context, op, pinned, plan, intent, plots);
                if (disclosure) {
                    try {
                        canSaveDisclosure = noteFeature() && (intent.destination === 1 ||
                            await canAddNote(context, context.workbook.worksheets.getItem(intent.worksheetIdentity), disclosureAddress(plan)));
                    } catch { canSaveDisclosure = false; }
                }
                return observed;
            });
            for (let index = 0; index < plots.length; index++) {
                const plot = plots[index];
                if (facts.backing?.[index]) { renderedPlots.push({ spec: plot }); continue; }
                let png;
                try { png = await renderPlot(scope, plot); }
                catch { chartFailure(requiresRouteReview(plot) || plot.renderer === "office.png" ? "output.chart-image-unavailable" : "output.rejected", plot); }
                checkpoint(op, pinned);
                if (!isPngImage(png) || (plot.artifactScoped || plot.renderer === "office.png") && png.length > 1_200_000)
                    chartFailure(requiresRouteReview(plot) || plot.renderer === "office.png" ? "output.chart-image-unavailable" : "output.rejected", plot);
                renderedPlots.push({ spec: plot, png });
            }
            checkpoint(op, pinned);
            checkOutputRevision(revision);
            const observationIdentity = token();
            const inspection = { intent, state: facts.state, observationIdentity, occupiedRegionIds: facts.occupiedRegionIds,
                hasValues: facts.hasValues, hasFormulas: facts.hasFormulas };
            const planDigests = await capturePlan(op, pinned, plan);
            checkOutputRevision(revision);
            prepared = { revision, plan: planDigests, intent: JSON.stringify(intent), facts, inspection, pinned, renderedPlots, disclosure, canSaveDisclosure };
            return { code: "workbook.ok", ...inspection, canSaveDisclosure, occupiedCells: facts.occupiedCells ?? [], plotBounds: facts.plotBoxes,
                chartDataBounds: facts.backing?.flatMap(item => item?.bounds ? [item.bounds] : []),
                ...(plots.some(requiresRouteReview) && {
                    chartInspection: { planIdentity: intent.planIdentity, targetIdentity: intent.targetIdentity,
                        workbookIdentity: intent.workbookIdentity, worksheetIdentity: intent.worksheetIdentity,
                        worksheetName: intent.worksheetName, observationIdentity, plotIds: plots.map(plot => plot.artifactId) },
                    plotDimensions: plots.map((plot, index) => {
                        const { width, height } = facts.anchoredPlots?.[index] ?? proposedPlotDimensions(plot);
                        return { width, height };
                    }),
                    chartRoutes: Object.fromEntries(plots.map((plot, i) => [plot.artifactId, facts.backing?.[i] ? plot.renderer ?? "office.xy" : "office.png"])),
                    chartSeriesSources: Object.fromEntries(plots.flatMap((plot, i) => {
                        const backing = facts.backing?.[i];
                        if (!backing) return [];
                        const tableArtifactId = backing.sources.find(series => series.tableArtifactId)?.tableArtifactId ?? null;
                        const kind = backing.bounds ? tableArtifactId ? "report-and-helpers" : "helpers" : "report";
                        return [[plot.artifactId, { kind, helperBounds: backing.bounds, tableArtifactId, series: backing.sources }]];
                    }))
                }),
                facts: { workbookAvailable: true, sheetExists: intent.destination === 0,
                identityUnambiguous: true, writable: true, protectedSheet: false, mergedConflict: false,
                canCreateWorksheet: true, worksheetNameValid: true, newWorksheetNameCollision: false } };
        });
    }
    const nativeValue = v => v.kind === "portable-error" ? "'" + portableError(v).display : v.kind === "blank" ? "" : v.kind === "number" ? v.numberValue : v.kind === "boolean" ? v.booleanValue : "'" + v.textValue;
    async function mutationSync(context, op, stage) {
        trace(op, `${stage}.sync.start`);
        try { await context.sync(); }
        catch (e) { op.nativeException = true; throw e; }
        trace(op, `${stage}.sync.end`);
    }
    function loadDrawingInventory(sheet) {
        const properties = "items/id,items/name,items/left,items/top,items/width,items/height";
        sheet.charts.load(properties);
        sheet.shapes.load(properties);
    }
    function drawingInventory(sheet) {
        return [sheet.charts.items, sheet.shapes.items].map(items => items.map(item =>
            [item.id, item.name, item.left, item.top, item.width, item.height]));
    }
    function matchingGeometry(drawing, expected) {
        return Object.keys(expected).every(key => Number.isFinite(drawing[key]) && Math.abs(drawing[key] - expected[key]) <= 0.1);
    }
    function loadDrawingState(drawing, image, includeGridlines = false) {
        if (image) {
            drawing.load("type,altTextTitle,altTextDescription,lockAspectRatio,rotation");
            return () => [drawing.type, drawing.altTextTitle, drawing.altTextDescription, drawing.lockAspectRatio, drawing.rotation];
        }
        const axes = [drawing.axes.categoryAxis, drawing.axes.valueAxis];
        function loadProperties() {
            drawing.load("chartType,plotVisibleOnly,displayBlanksAs");
            drawing.title.load("text,visible");
            drawing.legend.load("visible,position,overlay");
            drawing.series.load("items/name,items/chartType,items/markerStyle,items/markerForegroundColor,items/markerBackgroundColor,items/markerSize,items/smooth,items/format/line/color,items/format/line/lineStyle,items/format/line/weight");
            for (const axis of axes) {
                axis.load("minimum,maximum,majorUnit,visible");
                axis.title.load("text,visible");
                if (includeGridlines) axis.majorGridlines.load("visible");
            }
        }
        loadProperties();
        return async (context, reloadTarget) => {
            const series = drawing.series.items;
            if (series.length > 24) return null;
            const links = series.map(item => [
                item.getDimensionDataSourceString("XValues"), item.getDimensionDataSourceString("YValues")
            ]);
            const legends = drawing.legend.visible && drawing.legend.legendEntries
                ? series.map((_, i) => drawing.legend.legendEntries.getItemAt(i)) : [];
            legends.forEach(entry => entry.load("visible"));
            if (reloadTarget) { loadProperties(); reloadTarget(); }
            await context.sync();
            if (drawing.series.items.length !== series.length) return null;
            return [drawing.chartType, drawing.plotVisibleOnly, drawing.displayBlanksAs, drawing.title.text, drawing.title.visible,
                drawing.legend.visible, drawing.legend.position, drawing.legend.overlay, legends.map(entry => entry.visible),
                axes.map(axis => [axis.minimum, axis.maximum, axis.majorUnit, axis.visible, axis.title.text, axis.title.visible,
                    ...(includeGridlines ? [axis.majorGridlines.visible] : [])]),
                drawing.series.items.map((item, index) => [item.name, item.chartType, item.markerStyle, item.markerForegroundColor,
                    item.markerBackgroundColor, item.markerSize, item.smooth, item.format.line.color, item.format.line.lineStyle,
                    item.format.line.weight, ...links[index].map(link => link.value)])];
        };
    }
    async function reconcileOwnedPlot(op, bound, owned) {
        if (document() !== bound.pinned.document || !owned.sheetId) return;
        try {
            await scope.Excel.run(async context => {
                const sheet = context.workbook.worksheets.getItem(owned.sheetId);
                const range = owned.backing ? sheet.getRange(area(owned.backing.bounds)) : null;
                function loadTarget() {
                    sheet.load("id,name");
                    sheet.protection.load("protected");
                    context.workbook.protection.load("protected");
                    loadDrawingInventory(sheet);
                    range?.load("values,rowIndex,columnIndex,rowCount,columnCount");
                    return owned.backing?.endpointLinks ? loadWorksheetBackingFormulas(range) :
                        range?.getSpecialCellsOrNullObject("Formulas");
                }
                const sameTarget = () => document() === bound.pinned.document &&
                    document()?.mode === scope.Office?.DocumentMode?.ReadWrite &&
                    sheet.id === owned.sheetId && sheet.name === owned.sheetName &&
                    sheet.protection.protected === false && context.workbook.protection.protected === false;
                let formulas = loadTarget();
                await context.sync();
                if (!sameTarget()) return;
                if (owned.phase === "helper") {
                    if (!equal(drawingInventory(sheet), owned.before)) return;
                } else {
                    if (!owned.id || !owned.observed || owned.before[Number(owned.image)].some(item => item[0] === owned.id)) return;
                    const drawings = owned.image ? sheet.shapes.items : sheet.charts.items;
                    const matches = drawings.filter(item => item.id === owned.id);
                    const sameName = [...sheet.charts.items, ...sheet.shapes.items].filter(item => item.name === owned.name);
                    if (matches.length !== 1 || sameName.length !== 1 || matches[0] !== sameName[0] ||
                        !equal(plotBounds(matches[0]), owned.geometry) || typeof matches[0].delete !== "function") return;
                    const drawing = matches[0];
                    const readState = loadDrawingState(drawing, owned.image, owned.includeGridlines);
                    // Recheck identity, state and geometry before queueing deletion.
                    // A change in the other drawings can indicate a copied or replaced chart.
                    await context.sync();
                    if (owned.image) { loadTarget(); await context.sync(); }
                    const state = await readState(context, loadTarget);
                    const current = (owned.image ? sheet.shapes.items : sheet.charts.items).filter(item => item.id === owned.id);
                    if (!sameTarget() || !state || !equal(state, owned.observed) ||
                        current.length !== 1 || current[0].name !== owned.name ||
                        !equal(plotBounds(current[0]), owned.geometry) ||
                        !equal(drawingInventory(sheet).map((items, i) => items.filter(item =>
                            i !== Number(owned.image) || item[0] !== owned.id)), owned.before)) return;
                    current[0].delete();
                    formulas = loadTarget();
                    await mutationSync(context, op, "owned-plot-cleanup");
                    if (!sameTarget() || !equal(drawingInventory(sheet), owned.before)) return;
                    owned.phase = "deleted";
                }
                const bounds = owned.backing?.bounds;
                if (range && bounds && range.rowIndex === bounds.startRow - 1 && range.columnIndex === bounds.startColumn - 1 &&
                    range.rowCount === bounds.endRow - bounds.startRow + 1 && range.columnCount === bounds.endColumn - bounds.startColumn + 1 &&
                    worksheetBackingFormulasMatch(range, formulas, owned.backing, owned.sheetName) &&
                    equal(range.values, owned.backing.values) &&
                    sameTarget() && typeof range.clear === "function") {
                    range.clear("Contents");
                    await mutationSync(context, op, "owned-helper-cleanup");
                }
            });
        } catch { trace(op, "owned-plot.cleanup", "uncertain"); }
    }
    async function recoveryFootprint(context, op, candidate) {
        const workbook = context.workbook, sheet = workbook.worksheets.getItem(candidate.sheetId);
        sheet.load("id,name");
        sheet.protection.load("protected");
        workbook.protection.load("protected");
        loadDrawingInventory(sheet);
        await context.sync();
        checkpoint(op, candidate.pinned);
        if (document()?.mode !== scope.Office?.DocumentMode?.ReadWrite || sheet.id !== candidate.sheetId ||
            sheet.name !== candidate.sheetName || sheet.protection.protected !== false || workbook.protection.protected !== false)
            fail("output.manova-recovery-conflict");
        const inventory = drawingInventory(sheet);
        const fingerprints = [];
        for (const { report, bounds } of candidate.areas) {
            for (const tile of outputTiles({ bounds, rowCount: bounds.endRow - bounds.startRow + 1,
                columnCount: bounds.endColumn - bounds.startColumn + 1 })) {
                const item = inspectRange(sheet, tile.bounds, true);
                const styles = [];
                if (report) {
                    for (let r = 0; r < tile.rows; r++) for (let c = 0; c < tile.cols; c++)
                        styles.push(readPresentation(item.range.getCell(r, c)));
                    styles.forEach(loadPresentation);
                }
                await context.sync();
                checkpoint(op, candidate.pinned);
                if (obstructed(item)) fail("output.manova-recovery-conflict");
                fingerprints.push(await fragmentDigest(JSON.stringify([tile.bounds, item.range.values, item.range.formulas,
                    item.range.valueTypes, item.range.numberFormat, plotBounds(item.range), styles.map(({format, borders}) =>
                        [format.font.bold, format.font.color, format.font.name, format.font.size, format.horizontalAlignment,
                            format.fill.pattern, format.fill.color, borders.map(({border}) => [border.style, border.weight, border.color])])])));
            }
        }
        let disclosure = null;
        if (candidate.note && noteFeature()) {
            const note = sheet.notes.getItemOrNullObject(candidate.note);
            note.load("content");
            await context.sync();
            checkpoint(op, candidate.pinned);
            disclosure = note.isNullObject ? null : note.content;
            if (disclosure !== candidate.disclosure) fail("output.manova-recovery-conflict");
        }
        return { inventory, fingerprints, disclosure };
    }

    async function reconcileManovaWrite(id, lease) {
        return guarded(async op => {
            const candidate = recovery;
            if (!uncertain || !candidate || id !== candidate.id || lease !== candidate.pinned.token)
                fail("output.manova-recovery-conflict");
            if (source !== candidate.pinned) fail("input.preview-stale");
            const revision = outputRevision;
            await observe(op, candidate.pinned);
            const current = await scope.Excel.run(context => recoveryFootprint(context, op, candidate));
            if (!equal(current, candidate.expected)) fail("output.manova-recovery-conflict");
            await observe(op, candidate.pinned);
            checkpoint(op, candidate.pinned);
            checkOutputRevision(revision);
            // The async write including any owned cleanup has settled before guarded admits this check.
            if (recovery !== candidate || source !== candidate.pinned) fail("output.manova-recovery-conflict");
            clearOutput();
            recovery = null;
            uncertain = false;
            return { code: "output.manova-recovery-verified", recoveryAttempt: id };
        }, false, false, true);
    }
    function cancelManovaWrite(id) {
        if (id && operation?.manovaWriteId === id) operation.cancelled = true;
    }

    async function execute(plan, intent, consent) {
        return guarded(async op => {
            const bound = prepared; prepared = null; // Single-use, including refusals and failed attempts.
            const plots = bound?.renderedPlots.map(plot => plot.spec) ?? [];
            if (plots[0]?.manovaReport === true) op.manovaWriteId = intent.planIdentity;
            if (!bound || bound.intent !== JSON.stringify(intent)) fail("output.consent-stale");
            checkOutputRevision(bound.revision);
            try { validateProductionPlan(plan, intent, plots); }
            catch { fail("output.consent-stale"); }
            if (!await samePreparedPlan(op, bound.pinned, bound.plan, plan)) fail("output.consent-stale");
            checkpoint(op, bound.pinned);
            op.required = bound.facts.state === 1;
            if (op.required) {
                const c = consent?.inspection, expected = bound.inspection;
                if (!c || c.observationIdentity !== expected.observationIdentity || !equal(c.intent, expected.intent) || c.state !== 1 ||
                    !equal(c.occupiedRegionIds, expected.occupiedRegionIds) || c.hasValues !== expected.hasValues || c.hasFormulas !== expected.hasFormulas || typeof consent.approved !== "boolean") fail("output.consent-stale");
                op.approved = consent.approved;
                if (!consent.approved) return outcome(1, "output.cancelled", false, [], true, false);
            } else if (consent) fail("output.consent-stale");
            await observe(op, bound.pinned);
            const owned = [];
            let result;
            try {
                result = await scope.Excel.run(async context => {
                let fresh;
                try { fresh = await inspect(context, op, bound.pinned, plan, intent, plots); }
                catch (error) {
                    if (plots.some(plot => requiresRouteReview(plot) || plot.renderer != null) && [
                        "output.chart-backing-unavailable", "output.chart-placement-unavailable", "output.chart-native-unavailable",
                        "output.chart-helper-budget", "output.chart-image-disabled", "output.chart-image-unavailable", "output.chart-image-unsupported",
                        "output.chart-columns-unavailable", "output.chart-bars-unavailable", "output.chart-legend-unavailable"
                    ].includes(error?.safeCode)) fail("output.consent-stale");
                    throw error;
                }
                if (!equal(fresh, bound.facts)) fail("output.consent-stale");
                checkpoint(op, bound.pinned);
                checkOutputRevision(bound.revision);
                let sheet;
                // No request to create a worksheet is ever queued during inspection.
                if (intent.destination === 1) {
                    trace(op, "worksheet.add.before");
                    op.mutation = true;
                    op.creatingSheet = true;
                    sheet = context.workbook.worksheets.add(intent.worksheetName);
                }
                else sheet = context.workbook.worksheets.getItem(intent.worksheetIdentity);
                let anchors = fresh.anchoredPlots ?? [], measuredGuards = fresh.guardPoints;
                if (plots.length) {
                    if (bound.renderedPlots.some(item => item.png) && typeof sheet.shapes?.addImage !== "function") fail("output.rejected");
                    if (intent.destination === 1) {
                        const geometry = plots.map((plot, index) => {
                            const region = sheet.getRange(area(fresh.plotBoxes?.[index] ?? plot.bounds));
                            region.load(plotProperties);
                            return region;
                        });
                        await mutationSync(context, op, "worksheet-geometry");
                        if (op.cancelled || op.timedOut || document() !== bound.pinned.document) fail("user.cancelled");
                        anchors = geometry.map((region, index) => fresh.plotBoxes ? fitNewWorksheetPlot(plotBounds(region), plots[index]) : plotBounds(region));
                        if (anchors.some((anchor, index) => {
                            if (!anchor) return true;
                            if (!fresh.plotBoxes || !requiresRouteReview(plots[index])) return false;
                            const measured = proposedPlotDimensions(plots[index]);
                            return Math.abs(measured.width - anchor.width) > 0.1 || Math.abs(measured.height - anchor.height) > 0.1;
                        })) fail("output.target-invalid");
                        if (fresh.plotBoxes) measuredGuards = geometry.map(plotBounds);
                    }
                }
                const written = [];
                const tiled = (!plots.length || permitsTiledChartReport(plan, plots)) && tileOutputTables(plan, plots);
                if (tiled) {
                    op.confirmed = [];
                    sheet.load("id,name");
                    if (intent.destination === 1) await mutationSync(context, op, "worksheet-identity");
                    else await context.sync();
                    checkpoint(op, bound.pinned);
                    if (!boundedText(sheet.id, 1024) || sheet.name !== intent.worksheetName ||
                        (intent.destination === 0 && sheet.id !== intent.worksheetIdentity)) fail("output.target-invalid");
                    const tileRevision = intent.destination === 1 ? outputRevision : bound.revision;
                    for (const table of plan.tables) {
                        const present = tablePresenter(table);
                        for (const tile of outputTiles(table)) {
                            checkpoint(op, bound.pinned);
                            checkOutputRevision(tileRevision);
                            const range = sheet.getRange(area(tile.bounds));
                            const values = [], formats = [], presentations = [];
                            for (let y = 0; y < tile.rows; y++) {
                                const start = (tile.row + y) * table.columnCount + tile.column;
                                const cells = table.cells.slice(start, start + tile.cols);
                                values.push(cells.map(cell => nativeValue(cell.value)));
                                formats.push(cells.map(cell => cell.numberFormat));
                                cells.forEach((cell, x) => {
                                    const style = present(cell);
                                    const presentation = applyPresentation(range.getCell(y, x), style);
                                    presentations.push({ cell, y, x, style, presentation });
                                });
                            }
                            op.mutation = true;
                            op.activeOutputTile = { sheetId: sheet.id, bounds: tile.bounds };
                            range.values = values; range.numberFormat = formats;
                            range.load("values,formulas,numberFormat");
                            sheet.load("id,name");
                            presentations.forEach(({ presentation }) => loadPresentation(presentation));
                            const formulas = range.getSpecialCellsOrNullObject("Formulas");
                            await mutationSync(context, op, "table-tile");
                            op.activeOutputTile = null;
                            if (document() !== bound.pinned.document || sheet.name !== intent.worksheetName ||
                                (intent.destination === 0 && sheet.id !== intent.worksheetIdentity) ||
                                formulas.isNullObject !== true || presentations.some(({ cell, y, x, style, presentation }) =>
                                    !matchesNativeOutputValue(range.values[y][x], cell.value, scope.Office?.context?.platform === "OfficeOnline") ||
                                    range.numberFormat[y][x] !== cell.numberFormat ||
                                    presentation.format.font.bold !== style.bold ||
                                    representation(presentation.format.font.color) !== "hex6" ||
                                    presentation.format.font.color.toUpperCase() !== style.color ||
                                    ["font-name", "font-size", "alignment", "fill", "borders"].some(category =>
                                        !presentationMatches(presentation, style, category, scope.Office?.context?.platform === "OfficeOnline"))))
                                fail("output.mutation-uncertain");
                        }
                        op.confirmed.push(table.artifactId);
                    }
                    if (op.timedOut) fail("output.mutation-uncertain");
                    if (!plots.length) {
                        const disclosureSaved = await publishDisclosure(context, op, bound, sheet, plan);
                        op.completed = { ...outcome(0, "output.completed", true, op.confirmed, op.required, op.approved),
                            ...(disclosureSaved === undefined ? {} : { disclosureSaved }) };
                        return op.completed;
                    }
                }
                for (const table of tiled ? [] : plan.tables) {
                    const range = sheet.getRange(area(table.bounds));
                    const values = [], formats = [];
                    for (let r = 0; r < table.rowCount; r++) {
                        const cells = table.cells.slice(r * table.columnCount, (r + 1) * table.columnCount);
                        values.push(cells.map(c => nativeValue(c.value))); formats.push(cells.map(c => c.numberFormat));
                    }
                    op.mutation = true;
                    range.values = values; range.numberFormat = formats;
                    const styles = table.cells.map(tablePresenter(table));
                    const presentation = table.cells.map((c, i) => applyPresentation(range.getCell(c.row, c.column), styles[i]));
                    written.push({ range, presentation, styles, table });
                }
                if (measuredGuards) {
                    // Font or native worksheet layout changes can move a drawing across cell boundaries.
                    // Publish no drawing after such a change. The already-queued table write remains uncertain.
                    const boxes = intent.destination === 1 ? fresh.plotBoxes : [...fresh.plotBoxes,
                        ...fresh.backing.flatMap(item => item?.bounds ? [item.bounds] : [])];
                    const checks = boxes.map(bounds => { const range = sheet.getRange(area(bounds)); range.load(plotProperties); return range; });
                    await mutationSync(context, op, "plot-footprint");
                    if (checks.some((range, index) => !equal(plotBounds(range), measuredGuards[index]))) fail("output.mutation-uncertain");
                    checkpoint(op, bound.pinned);
                }
                const portable = plots.some(plot => plot.artifactScoped === true || plot.renderer != null);
                if (portable) {
                    sheet.load("id,name");
                    await mutationSync(context, op, "chart-target");
                    checkpoint(op, bound.pinned);
                    if (sheet.name !== intent.worksheetName ||
                        intent.destination === 0 && sheet.id !== intent.worksheetIdentity ||
                        !boundedText(sheet.id, 1024)) fail("output.consent-stale");
                    if (document()?.mode !== scope.Office?.DocumentMode?.ReadWrite) fail("output.target-unwritable");
                    checkChartRoutes(sheet, plots);
                    sheet.protection.load("protected");
                    context.workbook.protection.load("protected");
                    sheet.charts.load("items/left,items/top,items/width,items/height");
                    sheet.shapes.load("items/left,items/top,items/width,items/height");
                    const helperRanges = (fresh.backing ?? []).flatMap(item =>
                        item?.bounds ? [inspectRange(sheet, item.bounds, true)] : []);
                    await context.sync();
                    checkpoint(op, bound.pinned);
                    const drawings = worksheetDrawings(sheet);
                    if (sheet.protection.protected !== false || context.workbook.protection.protected !== false ||
                        anchors.some(anchor => overlapsAnyDrawing(anchor, drawings)) ||
                        helperRanges.some(item => obstructed(item) || containsValues(item.range) || containsFormulas(item) ||
                            overlapsAnyDrawing(plotBounds(item.range), drawings))) fail("output.consent-stale");
                }
                function loadTables() {
                for (const w of written) { w.range.load("values,formulas,numberFormat"); w.presentation.forEach(loadPresentation);
                    w.formulaAreas = w.range.getSpecialCellsOrNullObject("Formulas"); }
                sheet.load("id,name");
                }
                const verify = (category, test, detail = () => "") => {
                    trace(op, `verify.${category}.start`);
                    const matches = test(), reason = matches ? "" : detail();
                    trace(op, `verify.${category}`, matches ? "match" : `mismatch${reason ? ":" + reason : ""}`);
                    if (!matches) fail("output.mutation-uncertain");
                };
                function verifyTables() {
                verify("worksheet", () => document() === bound.pinned.document && boundedText(sheet.id, 1024) && sheet.name === intent.worksheetName &&
                    (intent.destination === 1 || sheet.id === intent.worksheetIdentity));
                const cells = written.flatMap(w => w.table.cells.map(c => ({ w, c, p: w.presentation[c.row * w.table.columnCount + c.column],
                    f: w.presentation[c.row * w.table.columnCount + c.column].format.font, s: w.styles[c.row * w.table.columnCount + c.column] })));
                const matrixMatches = (w, matrix) => Array.isArray(matrix) && matrix.length === w.table.rowCount && matrix.every(row => Array.isArray(row) && row.length === w.table.columnCount);
                verify("values", () => written.every(w => matrixMatches(w, w.range.values)) && cells.every(({ w, c }) =>
                    matchesNativeOutputValue(w.range.values[c.row][c.column], c.value, scope.Office?.context?.platform === "OfficeOnline")));
                verify("formulas", () => written.every(w => matrixMatches(w, w.range.formulas) && w.formulaAreas.isNullObject === true));
                verify("number-format", () => written.every(w => matrixMatches(w, w.range.numberFormat)) && cells.every(({ w, c }) => w.range.numberFormat[c.row][c.column] === c.numberFormat));
                verify("font-bold", () => cells.every(({ f, s }) => f.bold === s.bold));
                let colorMismatch;
                verify("font-color", () => { colorMismatch = cells.find(({ f, s }) => typeof f.color !== "string" || f.color.toUpperCase() !== s.color); return !colorMismatch; },
                    () => representation(colorMismatch.f.color));
                for (const category of ["font-name", "font-size", "alignment", "fill", "borders"])
                    verify(category, () => cells.every(({p, s}) => presentationMatches(p, s, category, scope.Office?.context?.platform === "OfficeOnline")));
                op.confirmed = plan.tables.map(t => t.artifactId);
                }
                function verifyPlot({ image, native, name, spec, expected, ownership }) {
                    const drawing = native?.chart ?? image;
                    verify("plot", () => boundedText(drawing.id, 1024) && (!ownership || drawing.id === ownership.id) && drawing.name === name &&
                        Object.keys(expected).every(key => Number.isFinite(drawing[key]) && Math.abs(drawing[key] - expected[key]) <= 0.1));
                    if (native) {
                        const sameNumber = (actual, expected) => matchesNativeOutputValue(actual,
                            { kind: "number", numberValue: expected }, scope.Office?.context?.platform === "OfficeOnline");
                        verify("chart-series", () => verifyWorksheetNativeChart(native, sameNumber, intent.worksheetName));
                    } else verify("plot-image", () => image.type === "Image" &&
                        image.altTextTitle === spec.caption && image.altTextDescription === spec.description);
                    op.confirmed.push(spec.artifactId);
                }
                let disclosureSaved;
                if (portable) {
                    if (!tiled) {
                        loadTables();
                        await mutationSync(context, op, "table-readback");
                        verifyTables();
                    }
                    disclosureSaved = await publishDisclosure(context, op, bound, sheet, plan);
                    checkpoint(op, bound.pinned);
                    if (op.manovaWriteId && (!bound.disclosure || disclosureSaved)) {
                        const candidate = { id: op.manovaWriteId, pinned: bound.pinned, sheetId: sheet.id,
                            sheetName: intent.worksheetName, disclosure: bound.disclosure,
                            note: disclosureSaved ? disclosureAddress(plan) : null,
                            areas: [...plan.tables.map(({bounds}) => ({bounds, report: true})),
                                ...[...(fresh.plotBoxes ?? []), ...fresh.backing.flatMap(item => item?.bounds ? [item.bounds] : [])]
                                    .map(bounds => ({bounds}))] };
                        candidate.expected = await recoveryFootprint(context, op, candidate);
                        op.recovery = candidate;
                    }
                }
                const artifacts = [];
                for (const [index, { spec, png }] of bound.renderedPlots.entries()) {
                    const { left, top, width, height } = anchors[index];
                    const factor = Math.min(width / spec.width, height / spec.height);
                    const expected = fresh.plotBoxes ? anchors[index] : { left, top, width: spec.width * factor, height: spec.height * factor };
                    const name = `BESHStat_${intent.planIdentity}_${index + 1}`;
                    trace(op, "plot.add.before");
                    op.mutation = true;
                    const backing = fresh.backing?.[index];
                    const ownership = portable ? {
                        name, sheetId: sheet.id, sheetName: intent.worksheetName, backing, expected, image: Boolean(png), phase: "helper",
                        includeGridlines: spec.scatter?.horizontalGridlines != null
                    } : null;
                    let helper;
                    if (ownership) {
                        loadDrawingInventory(sheet);
                        const data = backing?.bounds ? inspectRange(sheet, backing.bounds) : null;
                        await context.sync();
                        checkpoint(op, bound.pinned);
                        if (data && (obstructed(data) || containsValues(data.range) || containsFormulas(data))) fail("output.consent-stale");
                        ownership.before = drawingInventory(sheet);
                        if (ownership.before.some(items => items.some(item => item[1] === name))) fail("output.consent-stale");
                        owned.push(ownership);
                        if (backing?.bounds) {
                            helper = writeWorksheetChartBacking(sheet, backing, true);
                            await mutationSync(context, op, "chart-helper");
                            checkpoint(op, bound.pinned);
                            checkChartRoutes(sheet, [spec]);
                        }
                        ownership.phase = "creation-queued";
                    }
                    let artifact;
                    if (backing) {
                        const native = createWorksheetNativeChart(sheet, spec, backing, name, expected, helper,
                            chart => { if (ownership) chart.load("id,name," + plotProperties); });
                        artifact = { native, name, spec, expected, ownership };
                    } else {
                        const image = sheet.shapes.addImage(png);
                        if (ownership) image.load("id,name," + plotProperties);
                        image.name = name;
                        image.altTextTitle = spec.caption;
                        image.altTextDescription = spec.description;
                        image.lockAspectRatio = false;
                        Object.assign(image, expected);
                        artifact = { image, name, spec, expected, ownership };
                    }
                    if (!ownership) {
                        artifacts.push(artifact);
                        continue;
                    }
                    await mutationSync(context, op, "mutation");
                    const drawing = artifact.native?.chart ?? artifact.image;
                    ownership.id = drawing.id;
                    ownership.phase = "created";
                    if (drawing.name === name && matchingGeometry(drawing, expected)) ownership.geometry = plotBounds(drawing);
                    checkpoint(op, bound.pinned);
                    if (!boundedText(ownership.id, 1024) ||
                        ownership.before[Number(ownership.image)].some(item => item[0] === ownership.id))
                        fail("output.mutation-uncertain");
                    if (artifact.native) {
                        ownership.phase = "binding";
                        configureWorksheetNativeChart(sheet, artifact.native);
                        await mutationSync(context, op, "native-charts");
                        checkpoint(op, bound.pinned);
                        if (configureWorksheetNativePointLabels(artifact.native, intent.worksheetName))
                            await mutationSync(context, op, "chart-labels");
                        checkpoint(op, bound.pinned);
                        if (configureWorksheetChartLegend(artifact.native)) await mutationSync(context, op, "chart-legend");
                        if (usesEqualPlotUnits(spec)) {
                            checkpoint(op, bound.pinned);
                            const checkSource = () => checkpoint(op, bound.pinned);
                            const layout = (spec.artifactId === "pca-scores" || spec.artifactId === "pca-biplot") &&
                                (spec.scatter.automaticXRange || spec.scatter.automaticYRange)
                                ? await fitWorksheetPcaScorePlotArea(context, artifact.native, checkSource)
                                : await fitWorksheetCorrespondencePlotArea(context, drawing, spec.scatter, checkSource);
                            trace(op, isCorrespondenceMap(spec) ? "chart-correspondence-map-layout" :
                                spec.artifactId === "factor-loadings" ? "chart-factor-loading-layout" : "chart-pca-plot-layout", layout);
                        }
                        if (isDendrogram(spec)) {
                            checkpoint(op, bound.pinned);
                            const margin = await fitWorksheetDendrogramPlotArea(context, drawing, spec,
                                () => checkpoint(op, bound.pinned));
                            trace(op, "chart-dendrogram-label-margin", margin);
                        }
                    }
                    checkpoint(op, bound.pinned);
                    if (spec.renderer !== "office.columns") {
                        const readState = loadDrawingState(drawing, ownership.image, ownership.includeGridlines);
                        await context.sync();
                        const snapshot = await readState(context);
                        if (artifact.native ? ownsWorksheetNativeState(artifact.native, snapshot, intent.worksheetName)
                            : snapshot[0] === "Image" && snapshot[1] === spec.caption && snapshot[2] === spec.description &&
                                snapshot[3] === false && (snapshot[4] === 0 || snapshot[4] === undefined))
                            ownership.observed = snapshot;
                    }
                    checkpoint(op, bound.pinned);
                    if (artifact.native) loadWorksheetNativeChart(artifact.native, plotProperties);
                    else artifact.image.load(`${plotProperties},id,name,type,altTextTitle,altTextDescription`);
                    await mutationSync(context, op, "readback");
                    checkpoint(op, bound.pinned);
                    verifyPlot(artifact);
                    ownership.phase = "verified";
                }
                if (!portable) {
                    await mutationSync(context, op, "mutation");
                    const nativeCharts = artifacts.filter(artifact => artifact.native);
                    if (nativeCharts.length) {
                        if (op.cancelled || op.timedOut || document() !== bound.pinned.document) fail("user.cancelled");
                        nativeCharts.forEach(({ native }) => configureWorksheetNativeChart(sheet, native));
                        await mutationSync(context, op, "native-charts");
                    }
                    loadTables();
                artifacts.forEach(({ image, native }) => {
                    if (native) loadWorksheetNativeChart(native, plotProperties);
                    else image.load(`${plotProperties},id,name,type,altTextTitle,altTextDescription`);
                });
                await mutationSync(context, op, "readback");
                    verifyTables();
                    artifacts.forEach(verifyPlot);
                }
                // A timed-out caller has already received uncertainty, even if later readback matches.
                if (op.timedOut) fail("output.mutation-uncertain");
                if (!portable) disclosureSaved = await publishDisclosure(context, op, bound, sheet, plan);
                op.completed = { ...outcome(0, "output.completed", true, op.confirmed, op.required, op.approved),
                    ...(disclosureSaved === undefined ? {} : { disclosureSaved }) };
                return op.completed;
                });
            } catch (error) {
                if (plots[0]?.manovaReport === true) {
                    // Each ownership snapshot includes the drawings created before it.
                    for (const plot of owned.reverse()) await reconcileOwnedPlot(op, bound, plot);
                } else {
                    for (const plot of owned)
                        if (plot.phase !== "verified") await reconcileOwnedPlot(op, bound, plot);
                }
                throw error;
            }
            // A verified write consumes the destination observation. Keep the physical source
            // lease and its observers for a fresh inspection when no source event invalidated it.
            if (op.invalidated) await detach();
            return result;
        }, true);
    }
    async function dispose() { disposed = true; invalidate(); await ranges.dispose(); await detach(); }
    return Object.freeze({ pinSource,
        pinEnteredCategoricalSource: callback => pinEnteredPlacement(callback),
        scalarWorkbookContext,
        pinScalarPlacement: (expectedDocument, callback) => pinEnteredPlacement(callback, expectedDocument),
        pinSources, pinIndependentSources: (sources, callback) => pinSources(sources, callback, true),
        pinLinearTrainingAreas: (sources, callback) => pinSources(sources, callback, true, false, true, true),
        pinWorksheetPrefixes: (sources, callback) => pinSources(sources, callback, true, false, true),
        pinGraphicsSources: (sources, callback) => pinSources(sources, callback, true, false, true, false, true),
        beginCorrespondenceCapture, checkCorrespondenceCapture, pinCorrespondenceSource,
        pinRegressionSources: (sources, callback) => pinSources(sources, callback, true, true),
        readPairedSources: (sources, callback = null) => readPhysicalSources(sources, callback, "pair"),
        readAgreementSources: (sources, paired, callback = null) => readPhysicalSources(sources, callback, paired === true ? "agreement-pairs" : "icc"),
        checkSource, probeCharts, resolveNewWorksheetName, prepareOutput, execute, reconcileManovaWrite, cancelManovaWrite,
        beginOutputPlan, appendOutputPlan, finishOutputPlan, abortOutputPlan,
        resolveReference: (reference, handle) => guarded(() => ranges.resolve(reference, handle), false, true),
        captureSelection: single => guarded(() => ranges.selection(single), false, true),
        captureLinearSelection: sheetOnly => guarded(() => ranges.linearSelection(sheetOnly), false, true),
        beginCapture: (owner, output, callback, linear) => guarded(() => ranges.begin(owner, output, callback, linear), false, true),
        endCapture: (owner, cancel) => guarded(() => ranges.end(owner, cancel)),
        invalidate: () => { invalidate(); void ranges.stop(); }, clearOutput, dispose });
}
