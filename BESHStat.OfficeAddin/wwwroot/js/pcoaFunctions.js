(function registerPcoaFunctions() {
    'use strict';
    const installed = Symbol.for('beshstatng.pcoa-formulas.v1');
    if (globalThis[installed]) return;
    if (typeof globalThis.CustomFunctions?.associate !== 'function') {
        globalThis.Office?.onReady?.(() => {
            if (typeof globalThis.CustomFunctions?.associate === 'function') registerPcoaFunctions();
        });
        return;
    }
    const api = globalThis.CustomFunctions;
    const workerUrl = new URL('js/pcoaFormulaWorker.mjs', globalThis.location.href);
    const errors = new Set(['#REF!', '#VALUE!', '#NUM!', '#N/A', '#DIV/0!', '#NULL!', '#NAME?']);
    const maxPacket = 8 * 1024 * 1024;
    const timeoutMs = 45000;
    const pending = new Map();
    let worker;
    let generation = 0;
    let nextId = 0;
    let preferenceModule;

    function sendControl(request, kind, offer) {
        const current = request.worker;
        if (!current || current !== worker) return;
        current.source.postMessage({ version: 1, generation: current.generation, id: request.id, kind, ...(offer && { offer }) });
    }

    function finish(request, result, cancel = false) {
        if (pending.get(request.id) !== request) return;
        pending.delete(request.id);
        clearTimeout(request.timer);
        if (cancel) {
            try { sendControl(request, 'cancel'); } catch { reset(request.worker); }
        }
        request.resolve(result);
    }

    function reset(current) {
        if (!current || current !== worker) return;
        worker = undefined;
        clearTimeout(current.startupTimer);
        current.source.terminate();
        for (const request of pending.values())
            if (request.worker === current) finish(request, new api.Error('#N/A'));
    }

    function scalar(value) {
        return typeof value === 'string' && value.length <= 32767 || typeof value === 'boolean' ||
            typeof value === 'number' && Number.isFinite(value);
    }

    function readReply(reply, expectHandle) {
        if (typeof reply !== 'string' || reply.length > maxPacket) throw new Error('Invalid function reply.');
        const decoded = JSON.parse(reply);
        if (decoded?.version !== 1 || Object.keys(decoded).length !== 2)
            throw new Error('Invalid function reply envelope.');
        if (Object.hasOwn(decoded, 'error')) {
            if (!errors.has(decoded.error)) throw new Error('Invalid function error.');
            return { result: new api.Error(decoded.error) };
        }
        if (expectHandle && typeof decoded.offer === 'string' && /^PCOA:[a-f0-9]{32}$/.test(decoded.offer))
            return { result: decoded.offer, offer: decoded.offer };
        const value = decoded.value;
        if (!expectHandle && Array.isArray(value) && value.length && Array.isArray(value[0]) &&
            value[0].length && (value.length * value[0].length) <= 70000 &&
            value.every(row => Array.isArray(row) && row.length === value[0].length && row.every(scalar)))
            return { result: value };
        throw new Error('Invalid function result.');
    }

    function beginWorker() {
        const source = new Worker(workerUrl, { type: 'module' });
        const current = { source, generation: ++generation, ready: false, startupTimer: null };
        source.addEventListener('message', ({ data }) => {
            if (current !== worker || data?.generation !== current.generation) return;
            if (data.version === 1 && data.id === undefined && !current.ready) {
                if (data.kind === 'ready') {
                    current.ready = true;
                    clearTimeout(current.startupTimer);
                    return;
                }
                if (data.kind === 'startup-failed') { reset(current); return; }
            }
            if (!current.ready || typeof data.id !== 'string') return;
            const request = pending.get(data.id);
            if (!request || request.worker !== current) return;
            if (data.version !== 1) { finish(request, new api.Error('#VALUE!'), true); return; }
            if (data.fault === true && !Object.hasOwn(data, 'reply')) { reset(current); return; }
            try {
                if (Object.hasOwn(data, 'fault')) throw new Error('Invalid worker fault envelope.');
                const { result, offer } = readReply(data.reply, request.operation === 'fit');
                // Accept in the same turn as successful completion. The FIFO worker
                // queue accepts the handle before any dependent getter can dispatch.
                if (offer) sendControl(request, 'accept', offer);
                finish(request, result);
            } catch {
                finish(request, new api.Error('#VALUE!'), true);
            }
        });
        source.addEventListener('error', () => reset(current));
        source.addEventListener('messageerror', () => reset(current));
        // This timer belongs to the startup, even if its queue becomes empty.
        current.startupTimer = setTimeout(() => { if (!current.ready) reset(current); }, timeoutMs);
        return current;
    }

    async function readLimits() {
        try {
            preferenceModule ??= import(new URL('js/preferences.mjs', globalThis.location.href));
            const { loadPreferences } = await preferenceModule;
            const preferences = loadPreferences();
            return preferences.status === 'loaded' ? {
                inputLimit: Number(preferences.data.worksheetInputCells) || undefined,
                outputLimit: Number(preferences.data.worksheetOutputCells) || undefined
            } : {};
        } catch { return {}; }
    }

    function invoke(operation, args, invocation) {
        if (pending.size >= 16) return Promise.resolve(new api.Error('#N/A'));
        return new Promise(resolve => {
            const id = String(++nextId);
            const request = { id, operation, resolve, timer: null, worker: null };
            pending.set(id, request);
            const cancel = () => finish(request, new api.Error('#N/A'), true);
            if (invocation) invocation.onCanceled = cancel;
            if (pending.get(id) !== request) return;
            request.timer = setTimeout(() => {
                if (pending.get(id) !== request) return;
                if (request.worker && !request.worker.ready) reset(request.worker);
                else cancel();
            }, timeoutMs);

            function dispatch(limits) {
                if (pending.get(id) !== request) return;
                try {
                    const packet = JSON.stringify({ version: 1, operation, args, ...limits }, (_, cell) => {
                        if (cell && typeof cell === 'object' && errors.has(cell.code)) return { excelError: cell.code };
                        if (typeof cell === 'number' && !Number.isFinite(cell)) throw new Error('Nonfinite input.');
                        return cell;
                    });
                    if (packet.length > maxPacket) { finish(request, new api.Error('#NUM!')); return; }
                    const current = worker ??= beginWorker();
                    request.worker = current;
                    current.source.postMessage({ version: 1, generation: current.generation, id, kind: 'run', packet });
                } catch { finish(request, new api.Error('#VALUE!'), true); }
            }

            try {
                if (globalThis.localStorage) { void readLimits().then(dispatch); return; }
            } catch { /* Storage access is optional in the shared runtime. */ }
            dispatch({});
        });
    }

    const names = [
        ['PCOA_FIT', 'fit', 12], ['PCOA', 'scores-direct', 12],
        ['PCOA_SUMMARY', 'summary', 1], ['PCOA_EIGEN', 'eigen', 2],
        ['PCOA_SCORES', 'scores', 3], ['PCOA_MATRIX', 'matrix', 3],
        ['PCOA_PAIRS', 'pairs', 1], ['PCOA_VECTORS', 'vectors', 3]
    ];
    for (const [name, operation, arity] of names) {
        api.associate('MULTI.' + name.replaceAll('_', ''), (...args) => {
            const invocation = args.at(-1);
            const hasInvocation = invocation && typeof invocation === 'object' && !Array.isArray(invocation) &&
                !errors.has(invocation.code);
            return invoke(operation, hasInvocation ? args.slice(0, -1) : args.slice(0, arity),
                hasInvocation ? invocation : null);
        });
    }
    globalThis[installed] = true;
})();
