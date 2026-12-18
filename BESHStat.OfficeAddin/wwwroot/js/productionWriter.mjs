import { createRangeCapture } from "./rangeCapture.mjs";
import { tablePresenter, applyPresentation, loadPresentation, presentationMatches } from "./tablePresentation.mjs";
import { allocateWorksheetName, validWorksheetName, worksheetNameKey } from "./worksheetNames.mjs";
import { isPngImage, isWorksheetPlot, renderWorksheetPlot } from "./worksheetPlotImages.mjs";

// Production session protocol v1. Common table wire v1 remains unchanged.
// Explicit table wire v2 adds portable error descriptors displayed as quoted text.
// Tokens prove continuity of this Office document object, never a durable workbook ID.
const MAX = 10000, CHUNK = 2000;
const ordinalPlotIds = ["plot-ordinal.tau-b", "plot-ordinal.tau-c", "plot-ordinal.gamma", "plot-ordinal.somers"];
const fail = code => { throw Object.assign(new Error(code), { safeCode: code }); };
const boundedText = (s, max = 256) => typeof s === "string" && s.length > 0 && s.length <= max && !/[\u0000-\u001f\u007f]/.test(s);
const integer = (n, max) => Number.isSafeInteger(n) && n > 0 && n <= max;
const equal = (a, b) => JSON.stringify(a) === JSON.stringify(b);
function column(n) { let s = ""; for (; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; }
const area = b => `${column(b.startColumn)}${b.startRow}:${column(b.endColumn)}${b.endRow}`;
const box = b => b && integer(b.startRow, 1048576) && integer(b.endRow, 1048576) && integer(b.startColumn, 16384) && integer(b.endColumn, 16384) && b.endRow >= b.startRow && b.endColumn >= b.startColumn;
const intersects = (a, b) => a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn;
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
    if (![1, 2].includes(plan?.schemaVersion) || !intent || ![0, 1].includes(intent.destination) || plan.target?.destination !== intent.destination ||
        plan.target?.worksheetName !== intent.worksheetName || plan.target?.startRow !== intent.startRow || plan.target?.startColumn !== intent.startColumn ||
        !boundedText(intent.planIdentity) || !boundedText(intent.targetIdentity, 1024) || !boundedText(intent.workbookIdentity, 1024) ||
        !boundedText(intent.worksheetName, 31) || !Array.isArray(intent.regions) || !Array.isArray(plan.tables) || !plan.tables.length ||
        plan.tables.length > 64 || plan.tableCount !== plan.tables.length || !Array.isArray(plots) || plots.length > 4 ||
        (plots.length === 4 && !plots.every((plot, index) => plot?.artifactId === ordinalPlotIds[index])) ||
        plan.tables.length + plots.length !== intent.regions.length || (intent.guards?.length ?? 0) !== plots.length ||
        intent.reservations?.length) fail("output.rejected");
    let count = 0, bytes = 0, portableErrors = 0;
    const ids = new Set();
    for (let i = 0; i < plan.tables.length; i++) {
        const t = plan.tables[i], r = intent.regions[i], b = t.bounds;
        if (!box(b) || !boundedText(t.artifactId) || ids.has(t.artifactId) || t.autoFit !== false || !Array.isArray(t.cells) ||
            t.rowCount !== b.endRow - b.startRow + 1 || t.columnCount !== b.endColumn - b.startColumn + 1 ||
            t.cells.length !== t.rowCount * t.columnCount || r.artifactId !== t.artifactId || r.mayMutate !== true || !equal(r.bounds, b) ||
            plan.tables.slice(0, i).some(p => intersects(p.bounds, b))) fail("output.rejected");
        ids.add(t.artifactId); count += t.cells.length;
        if (count > MAX) fail("output.rejected");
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
            bytes += 1024 + 2 * ((v.textValue?.length || 0) + c.numberFormat.length);
            if (bytes > 67108864) fail("output.rejected");
        }
    }
    if (plan.schemaVersion === 2 && portableErrors === 0) fail("output.rejected");
    for (let i = 0; i < plots.length; i++) {
        const plot = plots[i], region = intent.regions[plan.tables.length + i];
        if (!isWorksheetPlot(plot) || !box(plot.bounds) || ids.has(plot.artifactId) ||
            plot.bounds.endRow - plot.bounds.startRow + 1 > 84 || plot.bounds.endColumn - plot.bounds.startColumn + 1 > 16 ||
            region.artifactId !== plot.artifactId || region.mayMutate !== true || !equal(region.bounds, plot.bounds) ||
            !equal(intent.guards[i], plot.bounds) || plan.tables.some(table => intersects(table.bounds, plot.bounds)) ||
            plots.slice(0, i).some(prior => intersects(prior.bounds, plot.bounds))) fail("output.rejected");
        ids.add(plot.artifactId);
    }
}

export function createProductionWriter(scope = globalThis, { timeoutMs = 30000, renderPlot = renderWorksheetPlot } = {}) {
    let disposed = false, busy = false, uncertain = false, epoch = 0, source = null, prepared = null, operation = null;
    let listeners = [], pickingOutput = false;
    const workbookIdentities = new WeakMap();
    const ranges = createRangeCapture(scope, {
        begin: async output => { prepared = null; if (output && source) { await observe({ cancelled: false }, source); pickingOutput = true; } },
        end: async (output, expected) => {
            if (output && source) {
                const pinned = source, op = { cancelled: false }; checkpoint(op, pinned);
                await scope.Excel.run(async context => {
                    const selected = loadSelection(context); await context.sync(); checkpoint(op, pinned);
                    const selection = meta(selected);
                    if (expected && Object.keys(selection).some(k => selection[k] !== expected[k])) fail("user.document-changed");
                    pinned.selection = selection;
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
    function invalidate() { pickingOutput = false; epoch++; source = null; prepared = null; if (operation) { operation.cancelled = true; operation.invalidated = true; } }
    function checkpoint(op, pinned = source) {
        if (disposed || op.cancelled || op.timedOut) fail("user.cancelled");
        if (!pinned || pinned.epoch !== epoch || document() !== pinned.document) fail("user.document-changed");
    }
    async function guarded(action, writing = false, capture = false) {
        if (capture) trace(operation, "capture.guard", uncertain ? "uncertain" : busy ? "busy" : disposed ? "disposed" : "available");
        if (disposed || busy) return writing ? outcome(2, "output.rejected") : { code: disposed ? "user.cancelled" : "host.busy" };
        if (uncertain) return writing ? outcome(2, "output.rejected") : { code: "output.mutation-uncertain" };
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
                why.startsWith("output.") ? why : why === "user.document-changed" ? "output.consent-stale" : "output.rejected", op.mutation, op.confirmed ?? [], op.required, op.approved);
                if (op.mutation) { source = null; prepared = null; epoch++; ranges.retire(); }
                traceResult(op, result); return result; }
            return { code: code(e) };
        } finally { clearTimeout(timer); if (settled) release(); }
    }
    async function detach() {
        const old = listeners; listeners = [];
        for (const owner of new Set(old.map(result => result.context))) try {
            await scope.Excel.run(owner, async context => { for (const result of old) if (result.context === owner) result.remove(); await context.sync(); });
        } catch { /* Closed host; callbacks remain inert after disposal/source retirement. */ }
    }
    async function watch(op, pinned) {
        await detach(); checkpoint(op, pinned);
        await scope.Excel.run(async context => {
            checkpoint(op, pinned);
            const sheets = context.workbook.worksheets;
            const changed = () => { if (!disposed && source === pinned) {
                epoch++; prepared = null;
                if (operation) operation.invalidated = true;
                trace(operation, "lifecycle.event", operation?.mutation ? "after-mutation-queued" : "before-mutation");
                // Own mutations cannot turn an observed completion into a cancellation.
                if (!operation?.mutation) try { void pinned.callback?.invokeMethodAsync("SourceInvalidated", pinned.token).catch(() => {}); } catch { /* Disposed callback. */ }
            } };
            const selectionChanged = () => { if (pinned.scalarPlacement) return; if (pickingOutput) { prepared = null; return; } changed(); };
            const events = [[sheets.onChanged, changed], [sheets.onSelectionChanged, selectionChanged], [sheets.onNameChanged, changed], [sheets.onDeleted, changed],
                [sheets.onAdded, changed], [sheets.onActivated, pinned.scalarPlacement ? changed : selectionChanged],
                [sheets.onProtectionChanged, changed], [sheets.onFormatChanged, changed], [context.workbook.onActivated, changed]];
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
    function checkEnteredWorksheet(sheet, pinned) {
        if (sheet.id !== pinned.entered.worksheetId || sheet.name !== pinned.entered.worksheetName)
            fail("user.document-changed");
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
                const sheet = loadActiveSheet(context);
                await context.sync(); checkpoint(op, pinned);
                checkEnteredWorksheet(sheet, pinned);
            });
            return;
        }
        if (pinned.paired) return observePaired(op, pinned);
        const parts = pinned.parts || [pinned];
        let bytes = 0;
        for (let i = 0; i < parts.length; i++) {
            const part = parts[i];
            const fingerprint = await observeRange(op, pinned, part, expected && (pinned.parts ? expected[i] : expected), size => {
                bytes += size; if (bytes > 67108864) fail("input.estimated-bytes");
            });
            part.fingerprint = fingerprint;
        }
        return pinned.fingerprint;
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
                            if (bytes > 67108864) fail("input.estimated-bytes");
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
        const actual = [], formulas = [];
        const m = part.meta;
        for (let r = 0; r < m.rowCount;) {
            const height = Math.min(m.rowCount - r, Math.max(1, Math.floor(CHUNK / m.columnCount)));
            for (let c = 0; c < m.columnCount; c += CHUNK) {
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
                        actual[index] = scalar(tile.values[y][x], tile.valueTypes[y][x], tile.numberFormat[y][x]);
                        formulas[index] = tile.formulas[y][x];
                        addBytes(1024 + 2 * ((typeof tile.values[y][x] === "string" ? tile.values[y][x].length : 0) + tile.numberFormat[y][x].length +
                            (typeof tile.formulas[y][x] === "string" ? tile.formulas[y][x].length : 0)));
                    }
                });
            }
            r += height;
        }
        if (expected && !equal(actual, expected)) fail("user.document-changed");
        const fingerprint = JSON.stringify([actual, formulas]);
        if (part.fingerprint && fingerprint !== part.fingerprint) fail("user.document-changed");
        return fingerprint;
    }
    async function pinSource(snapshot, callback = null, referenceHandle = null) {
        return guarded(async op => {
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            const reference = referenceHandle ? ranges.verify(referenceHandle, snapshot) : null;
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID) fail("office.unsupported-api");
            if (!snapshot || !integer(snapshot.rowCount, MAX) || !integer(snapshot.columnCount, MAX) ||
                snapshot.rowCount * snapshot.columnCount > MAX || !boundedText(snapshot.worksheetId, 1024) || !boundedText(snapshot.worksheetName, 256)) fail("user.input-invalid");
            const pinned = { epoch, document: document(), token: token(), callback, reference, meta: {
                worksheetId: snapshot.worksheetId, worksheetName: snapshot.worksheetName, startRow: snapshot.startRow,
                startColumn: snapshot.startColumn, rowCount: snapshot.rowCount, columnCount: snapshot.columnCount } };
            if (!pinned.document) fail("user.document-changed");
            source = pinned;
            await watch(op, pinned);
            const expected = snapshot.rows.flatMap(row => row.map(c => [c.kind, c.numberValue, c.textValue, c.booleanValue, c.numberFormat]));
            pinned.fingerprint = await observe(op, pinned, expected);
            ranges.bind(pinned.token, pinned.meta, reference);
            return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token };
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
                });
                return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token, ...pinned.entered };
            } catch (error) {
                invalidate();
                await detach();
                throw error;
            }
        });
    }
    async function pinSources(sources, callback = null, independent = false, regression = false) {
        return guarded(async op => {
            await ranges.stop(); invalidate(); op.cancelled = false; op.invalidated = false;
            ranges.retire();
            if (scope.Office?.context?.requirements?.isSetSupported("ExcelApi", "1.17") !== true || !scope.crypto?.randomUUID) fail("office.unsupported-api");
            if (!Array.isArray(sources) || sources.length !== 2) fail("input.invalid-reference");
            const parts = sources.map(({ snapshot: s, handle }) => {
                if (!s || (regression ? !integer(s.columnCount, MAX) : s.columnCount !== 1) || !integer(s.rowCount, MAX) || !integer(s.startRow, 1048576) ||
                    !integer(s.startColumn, 16384) || s.startRow + s.rowCount - 1 > 1048576 ||
                    s.startColumn + s.columnCount - 1 > 16384 ||
                    !boundedText(s.worksheetId, 1024) || !boundedText(s.worksheetName, 256) ||
                    !Array.isArray(s.rows) || s.rows.length !== s.rowCount || s.rows.some(r => !Array.isArray(r) || r.length !== s.columnCount)) fail("input.invalid-reference");
                const reference = regression && !handle ? null : ranges.verify(handle, s);
                return { reference, meta: { worksheetId: s.worksheetId, worksheetName: s.worksheetName, startRow: s.startRow,
                    startColumn: s.startColumn, rowCount: s.rowCount, columnCount: s.columnCount } };
            });
            const [a, b] = parts.map(p => p.meta);
            if (!independent && (a.worksheetId !== b.worksheetId || a.worksheetName !== b.worksheetName || a.startColumn === b.startColumn ||
                Math.max(a.startRow, b.startRow) > Math.min(a.startRow + a.rowCount - 1, b.startRow + b.rowCount - 1))) fail("input.long-alignment");
            if (regression && (b.rowCount > 513 || b.rowCount * b.columnCount > 8192)) fail("input.range-cells");
            if (a.rowCount * a.columnCount + b.rowCount * b.columnCount > MAX) fail("input.total-cells");
            const pinned = { epoch, document: document(), token: token(), callback, parts, meta: a };
            if (!pinned.document) fail("user.document-changed");
            source = pinned; await watch(op, pinned);
            const expected = sources.map(({ snapshot: s }) => s.rows.flatMap(row =>
                row.map(c => [c.kind, c.numberValue, c.textValue, c.booleanValue, c.numberFormat])));
            await observe(op, pinned, expected);
            checkpoint(op, pinned);
            if (regression) ranges.bind(pinned.token, a, parts[0].reference);
            return { code: "workbook.ok", sourceToken: pinned.token, sessionIdentity: pinned.token };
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
    const plotBounds = range => {
        const { left, top, width, height } = range;
        if (![left, top, width, height].every(Number.isFinite) || left < 0 || top < 0 || width <= 0 || height <= 0)
            fail("output.target-invalid");
        return { left, top, width, height };
    };
    const overlapsDrawing = (a, b) => a.left < b.left + b.width && b.left < a.left + a.width
        && a.top < b.top + b.height && b.top < a.top + a.height;
    const plotProperties = "left,top,width,height";
    async function inspect(context, op, pinned, plan, intent, plots) {
        checkpoint(op, pinned);
        if (intent.workbookIdentity !== pinned.token) fail("user.document-changed");
        const readWrite = scope.Office?.DocumentMode?.ReadWrite;
        if (typeof readWrite !== "string" || document()?.mode !== readWrite) fail("output.target-unwritable");
        const book = context.workbook, sheets = book.worksheets;
        const selected = pinned.entered ? loadActiveSheet(context) : loadSelection(context);
        book.protection.load("protected"); sheets.load("items/id,items/name");
        await context.sync(); checkpoint(op, pinned);
        if (pinned.entered) checkEnteredWorksheet(selected, pinned);
        else if (!equal(meta(selected), pinned.selection)) fail("user.document-changed");
        if (book.protection.protected !== false) fail("output.target-unwritable");
        const matching = sheets.items.filter(s => worksheetNameKey(s.name) === worksheetNameKey(intent.worksheetName));
        if (intent.destination === 1) {
            if (matching.length) fail("output.sheet-name-collision");
            if (!validWorksheetName(intent.worksheetName) || intent.worksheetIdentity !== null) fail("output.target-invalid");
            return { state: 0, occupiedRegionIds: [], hasValues: false, hasFormulas: false, fingerprint: "new-sheet" };
        }
        const match = matching.find(s => s.id === intent.worksheetIdentity);
        if (!match || match.name !== intent.worksheetName) fail("user.document-changed");
        const sheet = sheets.getItem(match.id); sheet.protection.load("protected");
        for (const part of pinned.entered ? [] : pinned.parts || [pinned]) {
            const m = part.reference?.original ?? part.meta;
            const sourceBounds = { startRow: m.startRow, startColumn: m.startColumn,
                endRow: m.startRow + m.rowCount - 1, endColumn: m.startColumn + m.columnCount - 1 };
            if (match.id === m.worksheetId && intent.regions.some(t => intersects(t.bounds, sourceBounds))) fail("output.target-invalid");
        }
        const ranges = intent.regions.map((region, index) => {
            const range = sheet.getRange(area(region.bounds)); range.load("values,formulas,valueTypes,numberFormat,hasSpill");
            if (index >= plan.tables.length) range.load(plotProperties);
            const merged = range.getMergedAreasOrNullObject(); // OrNullObject resolves isNullObject at sync.
            const tables = range.getTables(false); tables.load("items/id");
            const pivots = range.getPivotTables(false); pivots.load("items/id");
            const formulaAreas = range.getSpecialCellsOrNullObject("Formulas");
            return { range, merged, tables, pivots, formulaAreas };
        });
        if (plots.length) {
            if (typeof sheet.shapes?.load !== "function" || typeof sheet.charts?.load !== "function") fail("office.unsupported-api");
            const drawingProperties = "items/left,items/top,items/width,items/height";
            sheet.shapes.load(drawingProperties);
            sheet.charts.load(drawingProperties);
        }
        await context.sync(); checkpoint(op, pinned);
        if (sheet.protection.protected !== false) fail("output.target-unwritable");
        if (ranges.some(r => r.merged.isNullObject !== true)) fail("output.target-merged");
        if (ranges.some(r => r.range.hasSpill !== false || r.tables.items.length || r.pivots.items.length)) fail("output.target-invalid");
        const occupiedRegionIds = []; let hasValues = false, hasFormulas = false;
        for (let i = 0; i < ranges.length; i++) {
            const r = ranges[i].range;
            const values = r.valueTypes.some(row => row.some(t => t !== "Empty"));
            if (typeof ranges[i].formulaAreas.isNullObject !== "boolean") fail("output.occupancy-unverified");
            const formulas = !ranges[i].formulaAreas.isNullObject;
            if (i >= plan.tables.length && (values || formulas)) fail("output.target-invalid");
            hasValues ||= values; hasFormulas ||= formulas;
            if (values || formulas) occupiedRegionIds.push(plan.tables[i].artifactId);
        }
        const anchoredPlots = ranges.slice(plan.tables.length).map(item => plotBounds(item.range));
        if (anchoredPlots.length) {
            if (!Array.isArray(sheet.shapes.items) || !Array.isArray(sheet.charts.items)) fail("output.occupancy-unverified");
            const drawings = [...sheet.shapes.items, ...sheet.charts.items].map(plotBounds);
            if (anchoredPlots.some(anchor => drawings.some(drawing => overlapsDrawing(anchor, drawing)))) fail("output.target-invalid");
        }
        return { state: occupiedRegionIds.length ? 1 : 0, occupiedRegionIds, hasValues, hasFormulas,
            fingerprint: JSON.stringify(ranges.map(r => [r.range.values, r.range.formulas, r.range.valueTypes, r.range.numberFormat])),
            ...(anchoredPlots.length ? { anchoredPlots } : {}) };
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
    async function prepareOutput(plan, intent, id, plots = []) {
        return guarded(async op => {
            prepared = null; validateProductionPlan(plan, intent, plots);
            plots = plots.map(plot => ({ ...plot, bounds: { ...plot.bounds } }));
            const pinned = source;
            if (ranges.armed || pinned?.token !== id) fail("user.document-changed");
            const renderedPlots = [];
            if (plots.length && scope.Office?.context?.requirements?.isSetSupported?.("ExcelApi", "1.9") !== true)
                fail("office.unsupported-api");
            for (const plot of plots) {
                let png;
                try { png = await renderPlot(scope, plot); }
                catch { fail("output.rejected"); }
                checkpoint(op, pinned);
                if (!isPngImage(png)) fail("output.rejected");
                renderedPlots.push({ spec: plot, png });
            }
            await observe(op, pinned);
            const facts = await scope.Excel.run(context => inspect(context, op, pinned, plan, intent, plots));
            const observationIdentity = token();
            const inspection = { intent, state: facts.state, observationIdentity, occupiedRegionIds: facts.occupiedRegionIds,
                hasValues: facts.hasValues, hasFormulas: facts.hasFormulas };
            prepared = { plan: JSON.stringify(plan), intent: JSON.stringify(intent), facts, inspection, pinned, renderedPlots };
            return { code: "workbook.ok", ...inspection, facts: { workbookAvailable: true, sheetExists: intent.destination === 0,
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
    async function execute(plan, intent, consent) {
        return guarded(async op => {
            const bound = prepared; prepared = null; // Single-use, including refusals and failed attempts.
            const plots = bound?.renderedPlots.map(plot => plot.spec) ?? [];
            validateProductionPlan(plan, intent, plots);
            if (!bound || bound.plan !== JSON.stringify(plan) || bound.intent !== JSON.stringify(intent)) fail("output.consent-stale");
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
            const result = await scope.Excel.run(async context => {
                const fresh = await inspect(context, op, bound.pinned, plan, intent, plots);
                if (!equal(fresh, bound.facts)) fail("output.consent-stale");
                checkpoint(op, bound.pinned);
                let sheet;
                // No request to create a worksheet is ever queued during inspection.
                if (intent.destination === 1) { trace(op, "worksheet.add.before"); op.mutation = true; sheet = context.workbook.worksheets.add(intent.worksheetName); }
                else sheet = context.workbook.worksheets.getItem(intent.worksheetIdentity);
                let anchors = fresh.anchoredPlots ?? [];
                if (plots.length) {
                    if (typeof sheet.shapes?.addImage !== "function") fail("output.rejected");
                    if (intent.destination === 1) {
                        const geometry = plots.map(plot => { const region = sheet.getRange(area(plot.bounds)); region.load(plotProperties); return region; });
                        await mutationSync(context, op, "worksheet-geometry");
                        if (op.cancelled || op.timedOut || document() !== bound.pinned.document) fail("user.cancelled");
                        anchors = geometry.map(plotBounds);
                    }
                }
                const written = [];
                for (const table of plan.tables) {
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
                const images = bound.renderedPlots.map(({ spec, png }, index) => {
                    const { left, top, width, height } = anchors[index];
                    const factor = Math.min(width / spec.width, height / spec.height);
                    const expected = { left, top, width: spec.width * factor, height: spec.height * factor };
                    const name = `BESHStat_${intent.planIdentity}_${index + 1}`;
                    trace(op, "plot.add.before");
                    op.mutation = true;
                    const image = sheet.shapes.addImage(png);
                    image.name = name;
                    image.altTextTitle = spec.caption;
                    image.altTextDescription = spec.description;
                    image.lockAspectRatio = false;
                    Object.assign(image, expected);
                    return { image, name, spec, expected };
                });
                await mutationSync(context, op, "mutation"); // Cancellation cannot abort native mutation.
                for (const w of written) { w.range.load("values,formulas,numberFormat"); w.presentation.forEach(loadPresentation);
                    w.formulaAreas = w.range.getSpecialCellsOrNullObject("Formulas"); }
                sheet.load("id,name");
                images.forEach(({ image }) => image.load(`${plotProperties},id,name,type,altTextTitle,altTextDescription`));
                await mutationSync(context, op, "readback");
                const verify = (category, test, detail = () => "") => {
                    trace(op, `verify.${category}.start`);
                    const matches = test(), reason = matches ? "" : detail();
                    trace(op, `verify.${category}`, matches ? "match" : `mismatch${reason ? ":" + reason : ""}`);
                    if (!matches) fail("output.mutation-uncertain");
                };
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
                for (const { image, name, spec, expected } of images) {
                    verify("plot", () => boundedText(image.id, 1024) && image.type === "Image" && image.name === name &&
                        image.altTextTitle === spec.caption && image.altTextDescription === spec.description &&
                        Object.keys(expected).every(key => Number.isFinite(image[key]) && Math.abs(image[key] - expected[key]) <= 0.1));
                    op.confirmed.push(spec.artifactId);
                }
                // A timed-out caller has already received uncertainty, even if later readback matches.
                if (op.timedOut) fail("output.mutation-uncertain");
                source = null; epoch++; ranges.retire();
                op.completed = outcome(0, "output.completed", true, op.confirmed, op.required, op.approved);
                return op.completed;
            });
            // Remove subscriptions after the native write batch settles, using their owning context.
            // Listener cleanup cannot downgrade a verified write; stale closures are already inert.
            await detach();
            return result;
        }, true);
    }
    async function dispose() { disposed = true; invalidate(); await ranges.dispose(); await detach(); }
    return Object.freeze({ pinSource,
        pinEnteredCategoricalSource: callback => pinEnteredPlacement(callback),
        scalarWorkbookContext,
        pinScalarPlacement: (expectedDocument, callback) => pinEnteredPlacement(callback, expectedDocument),
        pinSources, pinIndependentSources: (sources, callback) => pinSources(sources, callback, true),
        pinRegressionSources: (sources, callback) => pinSources(sources, callback, true, true),
        readPairedSources: (sources, callback = null) => readPhysicalSources(sources, callback, "pair"),
        readAgreementSources: (sources, paired, callback = null) => readPhysicalSources(sources, callback, paired === true ? "agreement-pairs" : "icc"),
        checkSource, resolveNewWorksheetName, prepareOutput, execute,
        resolveReference: (reference, handle) => guarded(() => ranges.resolve(reference, handle), false, true),
        captureSelection: single => guarded(() => ranges.selection(single), false, true),
        beginCapture: (owner, output, callback) => guarded(() => ranges.begin(owner, output, callback), false, true),
        endCapture: (owner, cancel) => guarded(() => ranges.end(owner, cancel)),
        invalidate: () => { invalidate(); void ranges.stop(); }, clearOutput: () => { prepared = null; }, dispose });
}
