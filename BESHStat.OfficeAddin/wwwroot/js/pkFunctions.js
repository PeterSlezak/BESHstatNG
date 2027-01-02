// Loaded by the Custom Functions resource and the shared runtime page.
function registerBeshstatPkFunctions() {
    const installed = Symbol.for('beshstatng.pk-formulas.v1');
    const functions = globalThis.CustomFunctions;
    if (globalThis[installed]) return;
    if (typeof functions?.associate !== 'function') {
        const ready = globalThis.Office?.onReady?.();
        if (ready) Promise.resolve(ready).then(() => {
            if (typeof globalThis.CustomFunctions?.associate === 'function') registerBeshstatPkFunctions();
        }, () => {});
        return;
    }
    globalThis[installed] = true;

    const version = 1;
    const maxCells = 524288; // InputSizeLimits Office snapshot bytes / minimum bytes per cell.
    const maxWire = 24 * 1024 * 1024;
    const maxPending = 256;
    const maxQueuedWire = 64 * 1024 * 1024;
    const timeoutMs = 30000;
    const buildPattern = /^1(?:\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}){3}$/i;
    const outputErrors = new Set(['#DIV/0!', '#NUM!', '#VALUE!', '#N/A', '#NULL!']);
    const nativeError = code => new functions.Error(outputErrors.has(code) ? code : '#VALUE!');
    const workerUrl = new URL('/js/pkFormulaWorker.mjs', globalThis.location.href);
    let workbookDocument;
    let workbook;
    let active;
    let serial = 0;
    let officeReady;
    const columns = ['Endpoint', 'Value', 'Unit', 'Status', 'Tail'];
    const producers = new Map();
    const waiters = new Set();

    // Representative complete dispatcher responses are cross-checked in the managed and Node tests.
    const peakUnavailable = ['no-observed-sample'];
    const lastUnavailable = ['no-quantifiable-sample'];
    const intervalUnavailable = ['invalid-gap', 'outside-observed-support', 'unresolved-interval-boundaries',
        'invalid-time-zero-row'];
    const exposureUnavailable = [...lastUnavailable, ...intervalUnavailable];
    const terminalUnavailable = [...lastUnavailable, 'too-few-terminal-points', 'too-few-manual-terminal-points',
        'manual-terminal-row-unavailable', 'manual-terminal-row-order', 'manual-terminal-row-ineligible',
        'manual-terminal-gap', 'nondeclining-terminal', 'unresolved-terminal-decline'];
    const fittedUnavailable = [...terminalUnavailable, 'fitted-last-unavailable'];
    const observedTailUnavailable = [...exposureUnavailable, ...terminalUnavailable];
    const fittedTailUnavailable = [...exposureUnavailable, ...fittedUnavailable];

    function spillRows(profile) {
        const ev = profile.route === 'EV';
        const infusion = profile.route === 'INFUSION';
        const observedMrtUnavailable = infusion ? [...observedTailUnavailable, 'nonpositive-adjusted-mrt'] : observedTailUnavailable;
        const fittedMrtUnavailable = infusion ? [...fittedTailUnavailable, 'nonpositive-adjusted-mrt'] : fittedTailUnavailable;
        const auc = 'mg*h/L';
        const aumc = 'mg*h^2/L';
        const rows = new Map([
            ['Cmax', ['mg/L', 'observed', peakUnavailable]], ['Tmax', ['h', 'observed', peakUnavailable]],
            ['Clast', ['mg/L', 'observed', lastUnavailable]], ['Tlast', ['h', 'observed', lastUnavailable]],
            ['AUCt', [auc, 'observed', exposureUnavailable]], ['AUMCt', [aumc, 'observed', exposureUnavailable]],
            ['MRTt', ['h', 'observed', [...exposureUnavailable, 'zero-exposure']]],
            ['Lambdaz', ['1/h', 'terminal', terminalUnavailable]], ['Thalf', ['h', 'terminal', terminalUnavailable]],
            ['AUCi', [auc, 'observed', observedTailUnavailable]], ['AUMCi', [aumc, 'observed', observedTailUnavailable]],
            ['MRTi', ['h', 'observed', observedMrtUnavailable]],
            [ev ? 'CL/F' : 'CL', ['L/h', 'observed', observedTailUnavailable]],
            [ev ? 'Vz/F' : 'Vd', ['L', 'observed', observedTailUnavailable]],
            ['Clast_pre', ['mg/L', 'fitted', fittedUnavailable]],
            ['AUCi_pre', [auc, 'fitted', fittedTailUnavailable]], ['AUMCi_pre', [aumc, 'fitted', fittedTailUnavailable]],
            ['MRTi_pre', ['h', 'fitted', fittedMrtUnavailable]],
            [ev ? 'CL/F_pre' : 'CL_pre', ['L/h', 'fitted', fittedTailUnavailable]],
            [ev ? 'Vz/F_pre' : 'Vd_pre', ['L', 'fitted', fittedTailUnavailable]]
        ]);
        if (ev) {
            rows.set('lag-last-zero', ['h', 'observed', ['no-measured-leading-zero']]);
            rows.set('lag-first-positive', ['h', 'observed', lastUnavailable]);
        }
        for (const purpose of ['partial', 'cutoff']) {
            if (profile[purpose]) {
                rows.set(purpose + '-auc', [auc, 'observed', intervalUnavailable]);
                rows.set(purpose + '-aumc', [aumc, 'observed', intervalUnavailable]);
            }
        }
        for (const tail of ['observed', 'fitted']) {
            const reasons = tail === 'observed' ? observedTailUnavailable : fittedTailUnavailable;
            const mrtReasons = tail === 'observed' ? observedMrtUnavailable : fittedMrtUnavailable;
            rows.set('auc-extrap-fraction-' + tail, ['1', tail, reasons]);
            rows.set('aumc-extrap-fraction-' + tail, ['1', tail, reasons]);
            rows.set('mrt-raw-' + tail, ['h', tail, reasons]);
            rows.set('vss-' + tail, ['L', tail, ev ? ['route-not-applicable'] : mrtReasons, ev]);
        }
        return rows;
    }

    function decodeSpill(reply) {
        const { profile, value } = reply;
        if (reply.spillSchema !== 1 || !['EV', 'BOLUS', 'INFUSION'].includes(profile?.route) ||
            typeof profile.partial !== 'boolean' || typeof profile.cutoff !== 'boolean' ||
            !Array.isArray(value) || value.length * columns.length > 100000 ||
            !Array.isArray(value[0]) || value[0].length !== columns.length ||
            !columns.every((name, position) => value[0][position] === name)) throw new Error();
        const rows = spillRows(profile);
        if (value.length !== rows.size + 1) throw new Error();
        for (let index = 1; index < value.length; index++) {
            const row = value[index];
            if (!Array.isArray(row) || row.length !== columns.length) throw new Error();
            const [label, number, unit, status, tail] = row;
            const expected = rows.get(label);
            if (!expected || unit !== expected[0] || tail !== expected[1]) throw new Error();
            const valid = status === 'available' ? !expected[3] && Number.isFinite(number)
                : number === null && expected[2].includes(status);
            if (!valid) throw new Error();
            rows.delete(label);
        }
        return value.map((row, index) => index > 0 && row[1] === null ? [row[0], '', ...row.slice(2)] : row);
    }

    function currentDocument() {
        const office = globalThis.Office;
        try {
            const context = office?.context;
            if (context?.host === office?.HostType?.Excel &&
                context?.requirements?.isSetSupported('SharedRuntime', '1.1') === true)
                return context.document;
        } catch { }
    }

    function runtimeScope() {
        const live = currentDocument();
        if (live !== workbookDocument) {
            if (workbookDocument) {
                if (active) stop(active);
                for (const ticket of producers.values()) settleProducer(ticket, nativeError('#N/A'));
            }
            workbookDocument = live;
            workbook = live && globalThis.crypto?.randomUUID()?.replace(/-/g, '');
        }
        return workbook ? { workbook, document: live } : null;
    }

    function producerAt(address) {
        // A qualified cell can reserve invocation order during startup. Only runtimeScope grants workbook access.
        if (typeof address !== 'string' || address.length > 128) return null;
        const separator = address.lastIndexOf('!');
        const rawSheet = address.slice(0, separator);
        const cell = address.slice(separator + 1).replace(/\$/g, '').toUpperCase();
        if (separator <= 0 || /[\[\]\u0000-\u001f]/.test(rawSheet) || !/^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(cell))
            return null;
        const sheet = rawSheet.startsWith("'") && rawSheet.endsWith("'")
            ? rawSheet.slice(1, -1).replace(/''/g, "'") : rawSheet;
        return sheet ? JSON.stringify([sheet, cell]) : null;
    }

    function limits() {
        try {
            const raw = globalThis.localStorage?.getItem('beshstatng.office.preferences.v1');
            if (typeof raw !== 'string' || raw.length > 4096) return {};
            const settings = JSON.parse(raw);
            if (settings?.schemaVersion === 1) return {
                inputCells: typeof settings.worksheetInputCells === 'string' ? settings.worksheetInputCells : undefined,
                outputCells: typeof settings.worksheetOutputCells === 'string' ? settings.worksheetOutputCells : undefined
            };
        } catch { }
        return {};
    }

    function encodeCell(value, inMatrix) {
        if (value == null) return inMatrix ? { kind: 'blank' } : null;
        if (typeof value === 'string' || typeof value === 'boolean') return value;
        if (typeof value === 'number') return Number.isFinite(value) ? value : { kind: 'nonfinite' };
        if (value instanceof functions.Error) {
            const code = typeof value.code === 'string' && value.code.length <= 64 ? value.code : '';
            return { kind: 'error', raw: code, native: code };
        }
        return { kind: 'invalid' };
    }

    function encodeArgs(values) {
        let positions = 0;
        return values.map(value => {
            if (!Array.isArray(value)) return encodeCell(value, false);
            if (value.length > maxCells) throw '#NUM!';
            const width = Array.isArray(value[0]) ? value[0].length : 0;
            positions += width * value.length;
            if (positions > maxCells) throw '#NUM!';
            return value.map(row => {
                if (!Array.isArray(row) || row.length !== width) throw '#VALUE!';
                return Array.from(row, cell => encodeCell(cell, true));
            });
        });
    }

    function translate(response, operation) {
        if (typeof response !== 'string' || !response.length || response.length > maxWire) throw new Error();
        const reply = JSON.parse(response);
        if (reply?.version !== version) throw new Error();
        if (reply.kind === 'error' && typeof reply.code === 'string' && reply.code.length <= 64)
            return nativeError(reply.code);
        if (operation === 'PKNCA' && reply.kind === 'handle' && typeof reply.value === 'string' &&
            /^NCA:1:[0-9a-f]{32}$/i.test(reply.value)) return reply.value;
        if (operation === 'PKPARAMS' && reply.kind === 'matrix') return decodeSpill(reply);
        if (operation !== 'PKNCA' && operation !== 'PKPARAMS' &&
            reply.kind === 'number' && Number.isFinite(reply.value)) return reply.value;
        throw new Error();
    }

    function finish(run, pending, result) {
        if (!run.pending.delete(pending.id)) return;
        clearTimeout(pending.timer);
        run.queued -= pending.request.length;
        if (pending.ticket) pending.ticket.pending = undefined;
        pending.resolve(result);
    }

    function ownsProducer(ticket) {
        return producers.get(ticket.producer) === ticket;
    }

    function settleProducer(ticket, result) {
        if (!ownsProducer(ticket)) return;
        producers.delete(ticket.producer);
        waiters.delete(ticket.waiter);
        ticket.waiter = undefined;
        if (ticket.pending) finish(ticket.pending.run, ticket.pending, result);
        ticket.resolve(result);
    }

    function cancelProducer(ticket) {
        if (!ownsProducer(ticket)) return;
        const pending = ticket.pending;
        if (pending?.sent && pending.run === active && pending.scope.document === currentDocument()) {
            const invalidation = JSON.stringify({ version, operation: 'PKNCA', workbook: pending.scope.workbook,
                producer: ticket.producer, rejected: '#N/A' });
            void enqueue('PKNCA', invalidation, undefined, pending.scope, undefined, true);
        }
        settleProducer(ticket, nativeError('#N/A'));
    }

    function stop(run) {
        if (active !== run) return;
        active = undefined;
        run.worker.terminate();
        for (const pending of run.pending.values()) finish(run, pending, nativeError('#N/A'));
    }

    function send(run, pending) {
        if (run !== active || (pending.ticket && !ownsProducer(pending.ticket))) return;
        if (pending.scope && pending.scope.document !== currentDocument()) { stop(run); return; }
        try {
            pending.sent = true;
            run.worker.postMessage({ version, kind: 'invoke', build: run.build, id: pending.id, request: pending.request });
        } catch {
            stop(run);
        }
    }

    function start() {
        try {
            const worker = new Worker(workerUrl, { type: 'module', name: 'beshstat-pk-formulas' });
            const run = { worker, pending: new Map(), queued: 0 };
            active = run;
            worker.addEventListener('message', ({ data }) => {
                if (active !== run) return;
                if (data?.version !== version) { stop(run); return; }
                if (data.kind === 'ready' && !run.build && buildPattern.test(data.build)) {
                    run.build = data.build;
                    for (const pending of run.pending.values()) send(run, pending);
                    return;
                }
                if (data.kind !== 'reply' || !run.build || data.build !== run.build || !Number.isSafeInteger(data.id)) {
                    stop(run);
                    return;
                }
                const pending = run.pending.get(data.id);
                if (!pending || (pending.ticket && !ownsProducer(pending.ticket))) return;
                if (pending.scope && pending.scope.document !== currentDocument()) { stop(run); return; }
                try { finish(run, pending, translate(data.response, pending.operation)); }
                catch { stop(run); }
            });
            worker.addEventListener('error', event => { event.preventDefault?.(); stop(run); });
            worker.addEventListener('messageerror', () => stop(run));
            worker.postMessage({ version, kind: 'start' });
            return run;
        } catch {
            if (active) stop(active);
            return undefined;
        }
    }

    function enqueue(operation, request, invocation, scope, ticket, invalidate = false) {
        function dispatch(resolve) {
            const run = active ?? start();
            if (!run) { resolve(nativeError('#N/A')); return; }
            if (run.pending.size >= maxPending || run.queued + request.length > maxQueuedWire) {
                if (ticket || invalidate) stop(run); // Retire old bindings when replacement cannot be queued.
                resolve(nativeError('#NUM!'));
                return;
            }
            const id = ticket?.sequence ?? ++serial;
            const pending = { id, operation, request, resolve, scope, ticket, run };
            run.pending.set(id, pending);
            run.queued += request.length;
            if (ticket) ticket.pending = pending;
            else if (invocation) invocation.onCanceled = () => finish(run, pending, nativeError('#N/A'));
            pending.timer = setTimeout(() => stop(run), timeoutMs);
            if (run.build) send(run, pending);
        }
        if (!ticket) return new Promise(dispatch);
        if (ownsProducer(ticket)) dispatch(result => settleProducer(ticket, result));
        return ticket.result;
    }

    function finishReadiness(attempt, ready) {
        if (officeReady !== attempt) return;
        officeReady = undefined;
        clearTimeout(attempt.timer);
        for (const waiter of [...waiters]) {
            if (waiters.delete(waiter)) waiter(ready);
        }
    }

    function waitForOffice(waiter) {
        if (waiters.size >= maxPending || typeof globalThis.Office?.onReady !== 'function') return false;
        waiters.add(waiter);
        if (!officeReady) {
            const attempt = {};
            officeReady = attempt;
            attempt.timer = setTimeout(() => finishReadiness(attempt, false), 5000);
            try {
                Promise.resolve(globalThis.Office.onReady()).then(() => finishReadiness(attempt, true),
                    () => finishReadiness(attempt, false));
            } catch {
                Promise.resolve().then(() => finishReadiness(attempt, false));
            }
        }
        return true;
    }

    function calculate(operation, argumentCount, parts) {
        const last = parts.pop(); // Excel always sends the invocation as the last argument.
        const invocation = last != null && typeof last === 'object' && !Array.isArray(last) ? last : undefined;
        if (operation !== 'PKNCA' && operation !== 'PKPARAMS')
            return invokeFormula(operation, argumentCount, parts, invocation);
        const producer = producerAt(invocation?.address);
        if (!producer) return nativeError('#N/A');
        const scope = runtimeScope();
        if (operation === 'PKPARAMS') {
            if (scope) return invokeFormula(operation, argumentCount, parts, invocation, scope);
            return new Promise(resolve => {
                const waiter = ready => {
                    const verified = ready && runtimeScope();
                    resolve(verified ? invokeFormula(operation, argumentCount, parts, invocation, verified)
                        : nativeError('#N/A'));
                };
                invocation.onCanceled = () => { if (waiters.delete(waiter)) resolve(nativeError('#N/A')); };
                if (!waitForOffice(waiter)) resolve(nativeError('#N/A'));
            });
        }

        const previous = producers.get(producer);
        if (previous) settleProducer(previous, nativeError('#N/A'));
        if (producers.size >= maxPending) {
            if (active) stop(active);
            return nativeError('#NUM!');
        }
        const ticket = { producer, sequence: ++serial };
        ticket.result = new Promise(resolve => { ticket.resolve = resolve; });
        producers.set(producer, ticket);
        invocation.onCanceled = () => cancelProducer(ticket);
        if (scope) return invokeFormula(operation, argumentCount, parts, invocation, scope, ticket);

        ticket.waiter = ready => {
            if (!ownsProducer(ticket)) return;
            ticket.waiter = undefined;
            const verified = ready && runtimeScope();
            if (verified && ownsProducer(ticket)) invokeFormula(operation, argumentCount, parts, invocation, verified, ticket);
            else settleProducer(ticket, nativeError('#N/A'));
        };
        if (!waitForOffice(ticket.waiter)) settleProducer(ticket, nativeError('#N/A'));
        return ticket.result;
    }

    function invokeFormula(operation, argumentCount, parts, invocation, scope, ticket) {
        const base = { version, operation, workbook: scope?.workbook, producer: ticket?.producer, ...limits() };
        let request;
        try {
            if (parts.length > argumentCount) throw '#VALUE!';
            request = JSON.stringify({ ...base, args: encodeArgs(parts) });
            if (request.length > maxWire || new TextEncoder().encode(request).length > maxWire) throw '#NUM!';
        } catch (reason) {
            const rejected = reason === '#NUM!' ? reason : '#VALUE!';
            if (!ticket) return nativeError(rejected);
            request = JSON.stringify({ ...base, rejected });
        }
        return enqueue(operation, request, invocation, scope, ticket);
    }

    const register = (id, count, operation = id) =>
        functions.associate(id, (...parts) => calculate(operation, count, parts));
    for (const id of ['PKCMAX', 'PKTMAX', 'PKCLAST', 'PKTLAST', 'PKAUCT', 'PKAUMCT', 'PKMRTT', 'PKLAMBDAZ',
        'PKTHALF', 'PKAUCI', 'PKAUMCI', 'PKMRTI']) register(id, 6);
    register('PKCL', 7);
    register('PKVD', 7);
    for (const id of ['PKCLAST', 'PKAUCI', 'PKAUMCI', 'PKMRTI', 'PKCL', 'PKVD'])
        register(id + 'PRE', id === 'PKCL' || id === 'PKVD' ? 7 : 6, id + '_PRE');
    register('PKNCA', 16);
    register('PKPARAMS', 1);

    globalThis.addEventListener?.('pagehide', () => {
        if (active) stop(active);
        for (const ticket of producers.values()) settleProducer(ticket, nativeError('#N/A'));
        if (officeReady) finishReadiness(officeReady, false);
        workbookDocument = undefined;
        workbook = undefined;
    });
}
registerBeshstatPkFunctions();
