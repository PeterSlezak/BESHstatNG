import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "../../tests/office-contracts/js/portableOutputContracts.mjs";
import { createProductionWriter } from "../wwwroot/js/productionWriter.mjs";
import { pilotWorkbook } from "./helpers/pilotWorkbook.mjs";

const captures = process.env.BESHSTAT_LMM_CAPTURES;
const cases = {
    approve: "output.completed",
    decline: "output.cancelled",
    "changed-source": "output.consent-stale",
    "changed-formula": "output.consent-stale",
    "changed-plan": "output.consent-stale",
    "cancel-before-submission": "output.consent-stale",
};

function seed(book, source) {
    const { state, cells } = book;
    cells.clear();
    assert.equal(state.sheetId, source.worksheetId);
    state.selected = {
        row: source.startRow, col: source.startColumn, rows: source.rowCount, cols: source.columnCount,
    };
    for (const [r, row] of source.rows.entries()) for (const [c, cell] of row.entries()) {
        if (cell.kind === 1 || cell.kind === 2) {
            state.setCell(source.startRow + r, source.startColumn + c,
                cell.kind === 1 ? cell.numberValue : cell.textValue);
        }
    }
}

for (const [scenario, code] of captures ? Object.entries(cases) : []) {
    test(`compiled LMM writer ${scenario}`, async context => {
        const { source, document, plan, intent, plots } =
            JSON.parse(readFileSync(join(captures, "compiled-writer.json"), "utf8"));
        const artifacts = readDocument(document);
        assert.ok(artifacts.some(item => item.id === "table-lmm-fixed-effects"));
        assert.ok(artifacts.some(item => item.id === "table-lmm-residual-covariance"));
        assert.ok(artifacts.some(item => item.id === "table-lmm-observations"));
        assert.ok(artifacts.some(item => item.id === "table-lmm-marginal-covariance"));
        assert.ok(artifacts.some(item => item.id === "table-lmm-random-effects"));
        assert.equal(artifacts.some(item => item.kind === "plot"), false);
        assert.deepEqual(plots ?? [], []);

        const book = pilotWorkbook();
        const { state } = book;
        seed(book, source);
        const { startRow, startColumn } = plan.tables[0].bounds;
        state.setCell(startRow, startColumn, 5, "Double", "=2+3");
        const writer = createProductionWriter(book.scope);
        try {
            const lease = await writer.pinSource(source);
            assert.equal(lease.code, "workbook.ok");
            intent.workbookIdentity = lease.sessionIdentity;
            const inspection = await writer.prepareOutput(plan, intent, lease.sourceToken, []);
            assert.equal(inspection.code, "workbook.ok");
            assert.equal(inspection.state, 1);
            assert.equal(state.mutations, 0);
            assert.ok(inspection.occupiedCells.some(cell => cell.formula === "=2+3"));

            if (scenario === "changed-source") state.setCell(source.startRow + 1, source.startColumn, 42);
            if (scenario === "changed-formula") state.setCell(startRow, startColumn, 5, "Double", "=1+4");
            if (scenario === "changed-plan") intent.startColumn++;
            if (scenario === "cancel-before-submission") writer.invalidate();
            const result = await writer.execute(plan, intent, { inspection, approved: scenario !== "decline" });
            assert.equal(result.code, code);
            assert.equal(book.images.length, 0);
            assert.equal(book.charts.length, 0);
            context.diagnostic(JSON.stringify({ scenario, code: result.code, mutations: state.mutations }));
            if (scenario !== "approve") {
                assert.equal(state.mutations, 0);
                return;
            }
            assert.deepEqual(result.confirmedWrittenIds, intent.regions.map(region => region.artifactId));
            for (const table of plan.tables) for (const cell of table.cells) {
                const key = `${intent.worksheetIdentity}:${table.bounds.startRow + cell.row}:${table.bounds.startColumn + cell.column}`;
                const stored = book.cells.get(key);
                assert.equal(stored?.value ?? "", cell.value.numberValue ?? cell.value.booleanValue ?? cell.value.textValue ?? "", key);
                assert.equal(stored?.hasFormula ?? false, false, key);
                if (cell.isPValue) assert.equal(stored.format, plan.pvalueNumberFormat, key);
            }
            assert.equal(state.mutations, plan.tables.length);
        } finally {
            await writer.dispose();
        }
    });
}
