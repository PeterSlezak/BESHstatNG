import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import test from "node:test";
import { readDocument } from "./js/portableOutputContracts.mjs";

const captures = process.env.BESHSTAT_MMRM_CAPTURES;
const rows = table => Array.from({ length: table.rows }, (_, index) =>
    table.values.slice(index * table.columns, (index + 1) * table.columns).map(cell =>
        typeof cell.value === "bigint" ? Number(cell.value) : cell.value));
const near = (actual, expected) => assert.ok(typeof actual === "number" &&
    Math.abs(actual - expected) <= 8e-5 * Math.max(1, Math.abs(expected)), `${actual} vs ${expected}`);

function capture(name) {
    const path = join(captures, name + ".json");
    const artifacts = readDocument(readFileSync(path, "utf8"));
    return {
        artifacts,
        table: id => rows(artifacts.find(item => item.id === "table-mmrm-" + id).table),
    };
}

if (captures) {
    test("compiled MMRM A retains exact worksheet identities and marginal observations", () => {
        const { table } = capture("hand-A");
        const observations = table("observations").slice(1);
        assert.deepEqual(observations.map(row => row[0]), [8, 9, 10, 11, 12, 13]);
        assert.deepEqual(observations.map(row => row[4]), ["S1", "S1", "S2", "S2", "S3", "S3"]);
        assert.deepEqual(observations.map(row => row[5]), [0, 1, 0, 1, 0, 1]);
        for (const row of observations) {
            near(row[6], 1 + 2 * row[5]);
            near(row[7], row[1] - row[6]);
        }
        near(new Map(table("fit-statistics")).get("Log-likelihood"), 3.2224378170564);
    });

    test("compiled MMRM B preserves unstructured covariance and observed-design visit means", () => {
        const { table } = capture("hand-B");
        const covariance = table("residual-covariance").filter(row => typeof row[1] === "number");
        const outcomeVariance = 36 / 7;
        const check = (actual, expected) => assert.ok(typeof actual === "number" &&
            Math.abs(actual - expected) <= 2e-4 * outcomeVariance + 8e-4 * Math.max(Math.abs(actual), Math.abs(expected)));
        check(covariance[0][1], 10 / 3);
        check(covariance[0][2], 4);
        check(covariance[1][1], 4);
        check(covariance[1][2], 6);
        const means = table("means-by-visit").filter(row => typeof row[0] === "string" && /^Visit [01]$/.test(row[0]));
        assert.equal(means.length, 2);
        near(means[0][2], 3);
        near(means[1][2], 5);
    });
}
