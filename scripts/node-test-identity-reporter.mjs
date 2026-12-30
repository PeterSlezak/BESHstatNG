const cancellations = new Set(["cancelledByParent", "testAborted", "testTimeoutFailure"]);

function encode(record) {
    // Keep controls, Unicode line separators and misleading glyphs escaped in the ledger.
    return JSON.stringify(record).replace(/[\u007f-\uffff]/g,
        character => "\\u" + character.charCodeAt(0).toString(16).padStart(4, "0")) + "\n";
}

export default async function* testIdentityReporter(events) {
    yield encode({ kind: "header", version: 1, node: process.version, v8: process.versions.v8 });
    for await (const { type, data } of events) {
        if (type === "test:pass" || type === "test:fail") {
            const outcome = data.todo !== undefined && data.todo !== false ? "Todo" :
                data.skip !== undefined && data.skip !== false ? "Skipped" :
                cancellations.has(data.details?.error?.failureType) ? "Cancelled" :
                type === "test:pass" ? "Passed" : "Failed";
            yield encode({
                kind: "result", name: data.name, outcome, category: data.details?.type ?? "test",
                nesting: data.nesting, file: data.file, line: data.line, column: data.column,
                testNumber: data.testNumber,
            });
        }
        if (type === "test:summary" && data.file === undefined) {
            yield encode({ kind: "summary", counts: data.counts, success: data.success });
        }
    }
}
