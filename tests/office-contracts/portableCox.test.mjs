import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "./js/portableOutputContracts.mjs";

const captures = process.env.BESHSTAT_COX_CAPTURES;
const rows = table => Array.from({ length: table.rows }, (_, index) =>
    table.values.slice(index * table.columns, (index + 1) * table.columns).map(cell =>
        typeof cell.value === "bigint" ? Number(cell.value) : cell.value));
const near = (actual, expected) => assert.ok(typeof actual === "number" &&
    Math.abs(actual - expected) <= 2e-6 * Math.max(1, Math.abs(expected)), `${actual} vs ${expected}`);

if (captures) {
    test("compiled offset Cox A reports keyed observations and events from its three strata", () => {
        const path = join(captures, "A-stratified-Breslow.json");
        const document = readDocument(readFileSync(path, "utf8"));
        const find = id => rows(document.find(item => item.id === "table-cox-" + id).table);
        const coefficient = find("coefficients")[1];
        assert.equal(coefficient[0], "X");
        near(coefficient[1], Math.log(2));
        near(coefficient[2], Math.sqrt(1.5));
        near(coefficient[5], 2);
        const residuals = find("martingale").filter(row => typeof row[0] === "number");
        const expected = [[8,1,1,"A"], [9,2,0,"A"], [10,3,1,"B"], [11,4,0,"B"], [12,5,1,"C"], [13,6,0,"C"]];
        assert.deepEqual(residuals.map(row => row.slice(0, 4)), expected);
        const events = find("schoenfeld").filter(row => typeof row[0] === "number");
        assert.deepEqual(events.map(row => row.slice(0, 4)), expected.filter(row => row[2] === 1));
        near(find("covariance")[1][1], 1.5);
    });

    for (const [ties, variance] of [["Breslow", 2], ["Efron", 2], ["Exact", 3]]) {
        test(`compiled Cox B preserves ${ties} model information at beta zero`, () => {
            const path = join(captures, `B-${ties}.json`);
            const document = readDocument(readFileSync(path, "utf8"));
            const covariance = rows(document.find(item => item.id === "table-cox-covariance").table)[1];
            assert.equal(covariance[0], "X");
            near(covariance[1], variance);
        });
    }
}
