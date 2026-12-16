import test from "node:test";
import assert from "node:assert/strict";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { createWorkbookTransport } from "../wwwroot/js/workbookAdapter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const payload = "values,valueTypes,numberFormat,formulas";
const reference = (startColumn, startRow, rowCount, columnCount = 1) => ({
    addressDialect: 1, workbookId: "", workbookName: "", worksheetName: "Input",
    startRow, startColumn, rowCount, columnCount,
    address: `${String.fromCharCode(64 + startColumn)}${startRow}:${String.fromCharCode(63 + startColumn + columnCount)}${startRow + rowCount - 1}`
});

async function setup(references) {
    const fixture = pilotWorkbook();
    const transport = createWorkbookTransport(fixture.scope, { writer: createProductionWriter(fixture.scope) });
    const selections = [];
    for (const range of references) {
        const reply = await transport.resolveReference(range);
        assert.equal(reply.code, "workbook.ok");
        selections.push({ reference: reply.reference, handle: reply.handle });
    }
    return { ...fixture, transport, selections };
}

test("Passing–Bablok acquires ordered X, Y and optional group as one watched source", async () => {
    const kit = await setup([reference(1, 21, 5), reference(9, 20, 7), reference(5, 22, 4)]);
    try {
        for (const [column, value] of [[1, -0], [9, 21], [5, "Group A"]]) kit.state.setCell(24, column, value);
        let last = kit.state.loads.length;
        const loads = [];
        kit.state.hook = async () => {
            const count = kit.state.loads.slice(last).filter(item => item === payload).length;
            if (count) loads.push(count);
            last = kit.state.loads.length;
        };
        assert.notEqual((await kit.transport.readPairedSources(kit.selections)).code, "workbook.ok");
        const source = await kit.transport.readAgreementSources(kit.selections, true);
        assert.equal(source.code, "workbook.ok");
        assert.deepEqual(loads, [3]);
        assert.deepEqual(source.parts.map(p => [p.metadata.startRow, p.metadata.startColumn]), [[21, 1], [20, 9], [22, 5]]);
        assert.equal(source.parts[0].rows[3][0].negativeZero, true);
        assert.equal(source.parts[1].rows[4][0].numberValue, 21);
        assert.equal(source.parts[2].rows[2][0].textValue, "Group A");
        assert.equal((await kit.transport.checkSource(source.sourceToken)).code, "workbook.ok");
        kit.cells.get("sheet-1:24:5").value = "Group B";
        assert.equal((await kit.transport.checkSource(source.sourceToken)).code, "user.document-changed");
        assert.equal(kit.state.mutations, 0);
    } finally { await kit.transport.dispose(); }
});

test("Pointwise Deming acquires four roles and preserves a separately offset SD selection", async () => {
    const kit = await setup([reference(1, 21, 5), reference(9, 20, 7), reference(5, 23, 3), reference(6, 24, 2)]);
    try {
        kit.state.setCell(24, 5, 0.25);
        const source = await kit.transport.readAgreementSources(kit.selections, true);
        assert.equal(source.code, "workbook.ok");
        assert.deepEqual(source.parts.map(p => [p.metadata.startRow, p.metadata.startColumn]), [[21, 1], [20, 9], [23, 5], [24, 6]]);
        assert.equal(source.parts[2].rows[1][0].numberValue, 0.25);
        kit.state.setCell(24, 5, 0.5);
        assert.equal((await kit.transport.checkSource(source.sourceToken)).code, "user.document-changed");
        assert.equal(kit.state.mutations, 0);
    } finally { await kit.transport.dispose(); }
});

test("ICC acquires one subject-by-rater rectangle and invalidates on an edited internal rater cell", async () => {
    const kit = await setup([reference(4, 17, 3, 3)]);
    try {
        kit.state.setCell(17, 4, "Rater A");
        kit.state.setCell(18, 5, -0, "Double", "=0");
        kit.state.setCell(19, 6, 12);
        const source = await kit.transport.readAgreementSources(kit.selections, false);
        assert.equal(source.code, "workbook.ok");
        const [part] = source.parts;
        assert.deepEqual([part.metadata.address, part.metadata.startRow, part.metadata.startColumn],
            ["D17:F19", 17, 4]);
        assert.deepEqual(part.rows.map(row => row.length), [3, 3, 3]);
        assert.equal(part.rows[0][0].textValue, "Rater A");
        assert.equal(part.rows[1][1].negativeZero, true);
        assert.equal(part.rows[2][2].numberValue, 12);
        assert.equal((await kit.transport.checkSource(source.sourceToken)).code, "workbook.ok");
        kit.cells.get("sheet-1:18:5").formula = "=SUM(0)";
        assert.equal((await kit.transport.checkSource(source.sourceToken)).code, "user.document-changed");
        assert.equal(kit.state.mutations, 0);
    } finally { await kit.transport.dispose(); }
});

for (const [label, references] of [
    ["the group has no rows in common", [reference(1, 1, 10), reference(2, 1, 10), reference(3, 11, 5)]],
    ["a group repeats a measurement column", [reference(1, 1, 10), reference(2, 1, 10), reference(1, 2, 5)]]
]) {
    test(`Passing–Bablok rejects a source when ${label}`, async () => {
        const kit = await setup(references);
        try {
            const source = await kit.transport.readAgreementSources(kit.selections, true);
            assert.equal(source.code, "input.paired-alignment");
            assert.equal(kit.state.loads.filter(item => item === payload).length, 0);
            assert.equal(kit.state.mutations, 0);
        } finally { await kit.transport.dispose(); }
    });
}
