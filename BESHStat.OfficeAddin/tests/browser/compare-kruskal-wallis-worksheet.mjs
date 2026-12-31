import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { pathToFileURL } from "node:url";

const identity = ["group_a", "group_b", "n_a", "n_b"];
const dunn = [...identity, "pooled_difference", "dunn_se", "dunn_z", "dunn_raw"];
const conover = [...identity, "pooled_difference", "conover_se", "conover_t", "conover_df", "conover_raw"];
export const columns = {
    "Dunn Holm": [...dunn, "dunn_holm", "dunn_holm_decision"],
    "Dunn Bonferroni": [...dunn, "dunn_bonferroni", "dunn_bonferroni_decision"],
    "Conover Holm": [...conover, "conover_holm", "conover_holm_decision"],
    "Conover Bonferroni": [...conover, "conover_bonferroni", "conover_bonferroni_decision"],
    "DSCF": [...identity, "dscf_difference", "dscf_z", "dscf_q", "dscf_p", "dscf_p_decision"]
};
const methods = Object.keys(columns);
const pairs = ["A/B", "A/C", "A/D", "B/C", "B/D", "C/D"];
const keys = rows => rows.map(row => row.slice(0, 2).join("/")).sort();
const nativeNames = new Map(methods.map(method => [method.toLowerCase().replaceAll(" ", "-"), method]));

function assertPairSets(byMethod) {
    assert.deepEqual(Object.keys(byMethod).sort(), methods.toSorted(), "exact procedure/adjustment set");
    for (const [method, rows] of Object.entries(byMethod)) {
        assert.deepEqual(keys(rows), pairs, method + " exact pair set");
        for (const row of rows) assert.equal(row.length, columns[method].length, method + " column count");
    }
}

export function readWindows(trx) {
    const byMethod = {};
    for (const match of trx.replaceAll("&#xD;", "\r").matchAll(/KW worksheet\|([^\r\n<]+)/g)) {
        const [mode, ...row] = match[1].trim().split("|");
        const method = nativeNames.get(mode);
        assert.ok(method, "recognized native method " + mode);
        const typed = row.map((value, i) => i <= 1 || i === row.length - 1 ? value : Number(value));
        (byMethod[method] ??= []).push(typed);
    }
    assertPairSets(byMethod);
    return byMethod;
}

export function readReference(csv) {
    const [names, ...lines] = csv.trim().split(/\r?\n/).map(line => line.split(",").map(value => value.replace(/^"(.*)"$/, "$1")));
    assert.equal(new Set(names).size, names.length);
    assert.deepEqual(keys(lines), pairs, "exact independent reference pair set");
    return Object.fromEntries(methods.map(method => [method, lines.map(values => columns[method].map((name, i, fields) => {
        const index = names.indexOf(name);
        assert.ok(index >= 0, "missing reference column " + name);
        return i <= 1 || i === fields.length - 1 ? values[index] : Number(values[index]);
    }))]));
}

export function compareKruskalWallisReports(actual, expected) {
    assertPairSets(actual);
    assertPairSets(expected);
    const errors = {};
    for (const [method, rows] of Object.entries(actual)) {
        const reference = new Map(expected[method].map(row => [row.slice(0, 2).join("/"), row]));
        const maximum = { probability: 0, statistic: 0, pairs: rows.length };
        for (const row of rows) {
            const expectedRow = reference.get(row.slice(0, 2).join("/"));
            for (const [index, value] of row.entries()) {
                const expectedValue = expectedRow[index];
                const field = columns[method][index];
                if (index < 4 || index === row.length - 1 || field === "conover_df") {
                    assert.equal(value, expectedValue, method + " " + field);
                    continue;
                }
                assert.ok(Number.isFinite(value) && Number.isFinite(expectedValue), method + " typed " + field);
                const isProbability = field.endsWith("_raw") || field.endsWith("_holm") ||
                    field.endsWith("_bonferroni") || field === "dscf_p";
                const error = Math.abs(value - expectedValue);
                assert.ok(error <= (isProbability ? (method === "DSCF" ? 1e-8 : 1e-10) : 1e-11), method + " " + field);
                const category = isProbability ? "probability" : "statistic";
                maximum[category] = Math.max(maximum[category], error);
            }
        }
        errors[method] = maximum;
    }
    return errors;
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
    const [browserJson, nativeTrx, ...references] = process.argv.slice(2);
    assert.ok(browserJson && nativeTrx && references.length === 2, "expected browser JSON, native TRX, and R and Python reference CSVs");
    const office = JSON.parse(await readFile(browserJson, "utf8"));
    assert.deepEqual(office.results.map(result => result.locale).sort(), ["en", "sk"], "exact locales");
    const windows = readWindows(await readFile(nativeTrx, "utf8"));
    for (const result of office.results) {
        assert.deepEqual(result.errors, []);
        console.log(result.locale + " against Windows", JSON.stringify(compareKruskalWallisReports(result.pairs, windows)));
    }
    for (const path of references) {
        const reference = readReference(await readFile(path, "utf8"));
        console.log(path + " against Windows", JSON.stringify(compareKruskalWallisReports(windows, reference)));
        for (const result of office.results)
            console.log(path + " against " + result.locale, JSON.stringify(compareKruskalWallisReports(result.pairs, reference)));
    }
}
