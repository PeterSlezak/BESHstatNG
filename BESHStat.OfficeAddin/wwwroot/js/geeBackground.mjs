const version = 1;
const requestLimit = 24 * 1024 * 1024;
const documentLimit = 8 * 1024 * 1024;
const workerErrors = new Set(['gee.worker.protocol', 'gee.worker.version', 'gee.worker.startup', 'gee.worker.execution']);
const workflows = new Set(['gee', 'categorical-logit', 'basic-regression', 'normality', 'blocked', 'survival', 'cox', 'mmrm', 'lmm']);

export function createGeeBackground(createWorker = () => new Worker(new URL('./geeWorker.mjs', import.meta.url),
    { type: 'module', name: 'beshstat-gee' }), timeoutMs = 30000, normalityTimeoutMs = 180000) {
    let active;

    function stop(run, code, document) {
        if (active !== run) return;
        active = undefined;
        clearTimeout(run.timer);
        run.worker.removeEventListener('message', run.receive);
        run.worker.removeEventListener('error', run.error);
        run.worker.removeEventListener('messageerror', run.invalid);
        run.worker.terminate();
        run.complete({ code, document, fitted: run.fit });
    }

    function start(id, build, request, workflow = 'gee') {
        if (active) return Promise.resolve({ code: 'gee.worker.busy' });
        if (typeof id !== 'string' || !/^[0-9a-f]{32}$/.test(id) || typeof build !== 'string' || build.length > 128 ||
            typeof request !== 'string' || request.length < 1 || request.length > requestLimit ||
            !workflows.has(workflow))
            return Promise.resolve({ code: 'gee.worker.protocol' });

        return new Promise(complete => {
            let worker;
            try { worker = createWorker(); }
            catch { complete({ code: 'gee.worker.startup' }); return; }
            const run = { id, worker, complete, ready: false, fit: false };
            active = run;
            run.error = event => {
                event.preventDefault?.();
                stop(run, run.ready ? 'gee.worker.execution' : 'gee.worker.startup');
            };
            run.invalid = () => stop(run, 'gee.worker.protocol');
            run.receive = ({ data }) => {
                if (active !== run) return;
                if (data?.version !== version || data.id !== run.id) { run.invalid(); return; }
                switch (data.kind) {
                    case 'ready':
                        if (run.ready || data.build !== build) { run.invalid(); return; }
                        run.ready = true;
                        return;
                    case 'fit':
                        if (!run.ready || run.fit) { run.invalid(); return; }
                        run.fit = true;
                        return;
                    case 'fit-finished':
                        if (!run.fit || run.fitFinished) { run.invalid(); return; }
                        run.fitFinished = true;
                        return;
                    case 'result':
                        if (!run.ready || typeof data.document !== 'string' || data.document.length < 1 ||
                            data.document.length > documentLimit) { run.invalid(); return; }
                        stop(run, 'gee.worker.ok', data.document);
                        return;
                    case 'error':
                        stop(run, workerErrors.has(data.code) ? data.code : 'gee.worker.protocol');
                        return;
                    default: run.invalid();
                }
            };
            worker.addEventListener('message', run.receive);
            worker.addEventListener('error', run.error);
            worker.addEventListener('messageerror', run.invalid);
            run.timer = setTimeout(() => stop(run, 'gee.worker.timeout'),
                workflow === 'normality' ? normalityTimeoutMs : timeoutMs);
            try { worker.postMessage({ version, id, build, request, workflow }); }
            catch { stop(run, 'gee.worker.protocol'); }
        });
    }

    function cancel(id) {
        if (active?.id === id) stop(active, 'gee.worker.cancelled');
    }

    return { start, cancel };
}

export const { start, cancel } = createGeeBackground();
