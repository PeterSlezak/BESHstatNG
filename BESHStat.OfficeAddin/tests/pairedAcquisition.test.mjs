import test from "node:test";
import assert from "node:assert/strict";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport } from "../wwwroot/js/workbookAdapter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const payload = "values,valueTypes,numberFormat,formulas";
const reference = (column, first, last, worksheetName = "Input") => ({
    addressDialect: 1, workbookId: "", workbookName: "", worksheetName,
    startRow: first, startColumn: column.charCodeAt(0) - 64, rowCount: last - first + 1, columnCount: 1,
    address: `${column}${first}:${column}${last}`
});

async function setup(first = reference("A", 20, 25), second = reference("K", 22, 27)) {
    const fixture = pilotWorkbook();
    const transport = createWorkbookTransport(fixture.scope, { writer: createProductionWriter(fixture.scope) });
    const selections = [];
    for (const range of [first, second]) {
        const reply = await transport.resolveReference(range);
        assert.equal(reply.code, "workbook.ok");
        selections.push({ reference: reply.reference, handle: reply.handle });
    }
    return { ...fixture, transport, selections };
}

test("paired capture loads both physical columns in one payload sync and preserves offset row identity", async () => {
    const x = await setup();
    const { state, transport, selections } = x;
    [999, 888, 9, 13, 15, 20].forEach((value, row) => state.setCell(row + 20, 1, value));
    [8, 14, 12, 17, 777, 666].forEach((value, row) => state.setCell(row + 22, 11, value));
    let loads = state.loads.length;
    const payloadsPerSync = [];
    state.hook = async () => {
        const reads = state.loads.slice(loads).filter(item => item === payload).length;
        if (reads) payloadsPerSync.push(reads);
        loads = state.loads.length;
    };
    const observation = await transport.readPairedSources(selections);
    assert.equal(observation.code, "workbook.ok");
    assert.deepEqual(payloadsPerSync, [2]);
    assert.deepEqual(observation.parts.map(part => [part.metadata.startRow, part.metadata.startColumn]), [[20, 1], [22, 11]]);
    assert.deepEqual(observation.parts.map(part => part.rows.map(([cell]) => cell.numberValue)),
        [[999, 888, 9, 13, 15, 20], [8, 14, 12, 17, 777, 666]]);
    const repeated = await transport.readPairedSources(selections);
    assert.equal(repeated.code, "workbook.ok");
    assert.equal(repeated.workbookIdentity, observation.workbookIdentity);
    assert.notEqual(repeated.sourceToken, observation.sourceToken);
    assert.equal(state.mutations, 0);
    await transport.dispose();
});

for (const role of [0, 1]) for (const changed of ["value", "formula", "format", "signed zero"]) {
    test(`paired recheck rejects ${changed} changes in measurement ${role + 1}`, async () => {
        const x = await setup();
        const column = x.selections[role].reference.startColumn;
        x.state.setCell(22, column, -0, "Double", "=0");
        const read = await x.transport.readPairedSources(x.selections);
        assert.equal(read.code, "workbook.ok");
        const cell = read.parts[role].rows[22 - read.parts[role].metadata.startRow][0];
        assert.equal(cell.negativeZero, true);
        assert.ok(Object.is(cell.numberValue, -0));
        assert.equal((await x.transport.checkSource(read.sourceToken)).code, "workbook.ok");
        const stored = x.cells.get(`sheet-1:22:${column}`);
        if (changed === "value") stored.value = 11;
        if (changed === "formula") stored.formula = "=SUM(0)";
        if (changed === "format") stored.format = "0.00";
        if (changed === "signed zero") stored.value = 0;
        assert.equal((await x.transport.checkSource(read.sourceToken)).code, "user.document-changed");
        assert.equal(x.state.mutations, 0);
        await x.transport.dispose();
    });
}

test("whole-column paired selection is narrowed before payload and matches the bounded selection", async () => {
    const kit = pilotWorkbook();
    const transport = createWorkbookTransport(kit.scope, { writer: createProductionWriter(kit.scope) });
    for (const [row, a, b] of [[1, "Before", "After"], [2, 10, 8], [3, null, 6], [4, 20, null], [5, 30, 21]]) {
        if (a !== null) kit.state.setCell(row, 5, a);
        if (b !== null) kit.state.setCell(row, 10, b);
    }
    kit.state.setCell(1000, 19, "Outside both columns");
    async function read(last) {
        const selected = [];
        for (const col of ["E", "J"]) {
            const resolved = await transport.resolveReference(reference(col, 1, last));
            assert.equal(resolved.code, "workbook.ok");
            assert.equal(resolved.reference.rowCount, 5);
            selected.push({ reference: resolved.reference, handle: resolved.handle });
        }
        const paired = await transport.readPairedSources(selected);
        assert.equal(paired.code, "workbook.ok");
        return paired.parts;
    }
    assert.deepEqual(await read(1048576), await read(5));
    assert.equal(kit.state.mutations, 0);
    await transport.dispose();
});

for (const failure of ["separate rows", "different sheet", "larger than budget", "different document"]) {
    test(`paired capture refuses ${failure} before loading values`, async () => {
        let x;
        if (failure === "different sheet") {
            const kit = pilotWorkbook();
            kit.sheets.set("sheet-2", { id: "sheet-2", name: "Other" });
            const transport = createWorkbookTransport(kit.scope, { writer: createProductionWriter(kit.scope) });
            const choices = [];
            for (const ref of [reference("A", 20, 25), reference("K", 20, 25, "Other")]) {
                const resolved = await transport.resolveReference(ref);
                assert.equal(resolved.code, "workbook.ok");
                choices.push({ reference: resolved.reference, handle: resolved.handle });
            }
            x = { ...kit, transport, selections: choices };
        } else if (failure === "separate rows") x = await setup(reference("A", 1, 2), reference("K", 20, 22));
        else if (failure === "larger than budget") x = await setup(reference("A", 1, 6000), reference("K", 1, 6000));
        else { x = await setup(); x.state.document = { mode: "readWrite" }; }
        assert.notEqual((await x.transport.readPairedSources(x.selections)).code, "workbook.ok");
        assert.equal(x.state.loads.filter(item => item === payload).length, 0);
        assert.equal(x.state.mutations, 0);
        await x.transport.dispose();
    });
}

test("a change during the paired payload sync retires acquisition before publishing a snapshot", async () => {
    const x = await setup();
    x.state.hook = async () => {
        if (x.state.loads.includes(payload)) x.state.emit("onChanged");
    };
    const read = await x.transport.readPairedSources(x.selections);
    assert.equal(read.code, "user.document-changed");
    assert.equal(read.parts, undefined);
    assert.equal(x.state.listenerCount(), 0);
    assert.equal(x.state.mutations, 0);
    await x.transport.dispose();
});
