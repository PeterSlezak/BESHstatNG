// Each capture witness describes one native tile, in worksheet row order. The
// digest is local to the workbook session and never appears in diagnostics.
const general = "General";
const maxTileCells = 2000;
const maxTileBytes = 4 * 1024 * 1024;
const kinds = Object.freeze({ empty: 0, integer: 1, double: 1, string: 2, boolean: 3, error: 4 });
const encoder = new TextEncoder();
const fail = safeCode => { throw Object.assign(new Error(safeCode), { safeCode }); };

function nativeCell(values, types, formats, formulas, row, column) {
    const type = types[row][column];
    const spelling = typeof type === "string" ? type.toLowerCase() : null;
    const kind = Object.hasOwn(kinds, spelling) ? kinds[spelling] : -1;
    const value = values[row][column], format = formats[row][column], formula = formulas[row][column];
    const formulaType = typeof formula;
    if (kind < 0 || typeof format !== "string" || format.length > 32767 ||
        (kind === 0 && value !== "" && value !== null) ||
        (kind === 1 && (typeof value !== "number" || !Number.isFinite(value))) ||
        ((kind === 2 || kind === 4) && (typeof value !== "string" || value.length > 32767)) ||
        (kind === 3 && typeof value !== "boolean") ||
        (formula !== null && formulaType !== "string" && formulaType !== "boolean" && formulaType !== "number") ||
        (formulaType === "string" && formula.length > 32767) ||
        (formulaType === "number" && !Number.isFinite(formula))) fail("host.invalid-response");
    return kind;
}

export async function correspondenceTileWitness(scope, tile, rows, columns) {
    const matrices = [tile.values, tile.valueTypes, tile.numberFormat, tile.formulas];
    const cells = rows * columns;
    if (cells < 1 || cells > maxTileCells || matrices.some(matrix =>
        !Array.isArray(matrix) || matrix.length !== rows ||
        matrix.some(row => !Array.isArray(row) || row.length !== columns))) fail("host.invalid-response");

    const [values, types, formats, formulas] = matrices;
    let plain = true, mixedBytes = 0;
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) {
        const kind = nativeCell(values, types, formats, formulas, r, c);
        const value = values[r][c], format = formats[r][c], formula = formulas[r][c];
        plain &&= kind === 1 && format === general && Object.is(value, formula);
        // Bound mixed native text, normalized records, worst-case escaped UTF-16
        // and encoded payload before creating the first normalized row.
        mixedBytes += 192 + 24 * (format.length + (typeof value === "string" ? value.length : 0) +
            (typeof formula === "string" ? formula.length : 0));
    }

    let payload;
    if (plain) {
        // Numeric type aliases are equal, and the formula of a literal is its
        // value. Store the exact binary64, including its zero sign, once.
        payload = new Uint8Array(1 + 8 * cells);
        const data = new DataView(payload.buffer);
        data.setUint8(0, 1);
        let index = 1;
        for (const row of values) for (const value of row) {
            data.setFloat64(index, value, true);
            index += 8;
        }
    } else {
        if (mixedBytes > maxTileBytes) fail("input.estimated-bytes");
        // JSON escaping preserves arbitrary UTF-16. Canonicalize blank values
        // and integer/double aliases exactly as the production scalar reader.
        const canonical = values.map((row, r) => row.map((value, c) => {
            const kind = kinds[types[r][c].toLowerCase()];
            const formula = formulas[r][c];
            return [kind, kind === 0 ? "" : value, Object.is(value, -0), formats[r][c], formula, Object.is(formula, -0)];
        }));
        payload = encoder.encode("2" + JSON.stringify(canonical));
    }
    const digest = new Uint8Array(await (scope.crypto?.subtle ?? globalThis.crypto.subtle).digest("SHA-256", payload));
    return Array.from(digest, byte => byte.toString(16).padStart(2, "0")).join("");
}
