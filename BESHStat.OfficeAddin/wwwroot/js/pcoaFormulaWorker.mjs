async function startWasm() {
    const { dotnet } = await import('../_framework/dotnet.js');
    const host = await dotnet.withApplicationEnvironment('Production').create();
    const exports = await host.getAssemblyExports('BESHStat.OfficeAddin');
    return exports.BESHStat.OfficeAddin.Services.PcoaFormulaWorkerEntry;
}

export function startPcoaFormulaWorker(scope, loadRuntime = startWasm, enqueue = callback => setTimeout(callback, 0)) {
    let api, workerGeneration, scheduled = false, draining = false, failed = false;
    const queued = new Map();

    function schedule() {
        if (failed || scheduled || draining || queued.size === 0) return;
        scheduled = true;
        // Give queued cancellations their own event turn before the next synchronous
        // Wasm calculation. A running fit can only stage a result until accepted.
        enqueue(runOne);
    }

    async function runOne() {
        scheduled = false;
        draining = true;
        try {
            if (!api && queued.size) {
                try { api = await loadRuntime(); }
                catch {
                    failed = true;
                    queued.clear();
                    scope.postMessage({ version: 1, generation: workerGeneration, kind: 'startup-failed' });
                    return;
                }
                scope.postMessage({ version: 1, generation: workerGeneration, kind: 'ready' });
            }
            const next = queued.values().next();
            if (next.done) return;
            const { id, generation, packet } = next.value;
            queued.delete(id);
            try {
                const reply = api.Dispatch(packet, id);
                scope.postMessage({ version: 1, generation, id, reply });
            } catch {
                scope.postMessage({ version: 1, generation, id, fault: true });
            }
        } finally {
            draining = false;
            schedule();
        }
    }

    scope.addEventListener('message', ({ data }) => {
        if (failed || data?.version !== 1 || !Number.isSafeInteger(data.generation) ||
            typeof data.id !== 'string' || !/^\d{1,20}$/.test(data.id)) return;
        workerGeneration ??= data.generation;
        if (workerGeneration !== data.generation) return;
        if (data.kind === 'cancel') {
            queued.delete(data.id);
            api?.Cancel(data.id);
        } else if (data.kind === 'accept' && typeof data.offer === 'string') {
            api?.Accept(data.id, data.offer);
        } else if (data.kind === 'run' && typeof data.packet === 'string' && !queued.has(data.id) &&
            data.packet.length <= 8 * 1024 * 1024) {
            if (queued.size >= 16) {
                scope.postMessage({ version: 1, generation: data.generation, id: data.id, reply: '{"version":1,"error":"#N/A"}' });
                return;
            }
            queued.set(data.id, data);
            schedule();
        }
    });
}

if (typeof self !== "undefined" && typeof window === "undefined") startPcoaFormulaWorker(self);
