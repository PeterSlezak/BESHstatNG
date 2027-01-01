import { verifyCorrespondencePage } from './correspondencePageIntegrity.mjs';

const version = 1;
const requestLimit = 24 * 1024 * 1024;
const documentLimit = 8 * 1024 * 1024;
const queuedResultCharacters = 64 * 1024 * 1024;
const workerErrors = new Set(['gee.worker.protocol', 'gee.worker.version', 'gee.worker.startup', 'gee.worker.execution']);
const geePhases = ['decode-start', 'decode-end', 'prepare-start', 'prepare-end', 'encode-start', 'encode-end'];
const workflows = new Set(['gee', 'categorical-logit', 'basic-regression', 'normality', 'distribution', 'distribution-curve', 'blocked', 'kruskal-wallis', 'survival', 'competing-risk', 'cox', 'mmrm', 'lmm', 'multivariate', 'ancova', 'manova', 'spc', 'psm', 'sankey', 'polar', 'graphics', 'pk-nca']);

export function createGeeBackground(createWorker = workflow => new Worker(workflow === 'competing-risk'
    ? new URL('./competingRiskWorker.mjs', import.meta.url) : new URL('./geeWorker.mjs', import.meta.url),
    { type: 'module', name: 'beshstat-gee' }), timeoutMs = 30000, normalityTimeoutMs = 180000) {
    let active;
    let retainedCompetingRisk;
    let retainedManova;
    let completedPages;
    let worksheetFault;
    let correspondenceTiming;

    function correspondenceTransferTimingEnabled() {
        return globalThis.__beshstatTransferTiming === true;
    }

    function stop(run, code, document, pages) {
        if (active !== run) return;
        active = undefined;
        clearTimeout(run.timer);
        if (run.streaming && code !== 'gee.worker.ok') worksheetFault = { id: run.id, code };
        run.worker.removeEventListener('message', run.receive);
        run.worker.removeEventListener('error', run.error);
        run.worker.removeEventListener('messageerror', run.invalid);
        run.ack?.complete({ code });
        run.page?.complete({ code });
        if (code === 'gee.worker.ok' && run.workflow === 'competing-risk')
            retainedCompetingRisk = run.worker;
        else if (code === 'gee.worker.ok' && run.workflow === 'manova') retainedManova = run.worker;
        else run.worker.terminate();
        if (pages && run.pullPages) completedPages = { id: run.id, pages, next: 0, progress: run.progress };
        run.complete({ code, document, ...(pages && (run.pullPages ? { pageCount: pages.length } : { pages })),
            fitted: run.fit, ...(run.projected && { projected: true }) });
    }

    function advance(run) {
        run.progress++;
        clearTimeout(run.timer);
        run.timer = setTimeout(() => stop(run, 'gee.worker.timeout'),
            ['normality', 'kruskal-wallis', 'manova'].includes(run.workflow) ? normalityTimeoutMs : timeoutMs);
    }

    function progress(id) {
        if (active?.id === id) return active.progress;
        if (completedPages?.id === id) return completedPages.progress;
        return 0;
    }

    function start(id, build, request, workflow = 'gee', pullPages = false, paged = false) {
        if (active) return Promise.resolve({ code: 'gee.worker.busy' });
        if (typeof id !== 'string' || !/^[0-9a-f]{32}$/.test(id) || typeof build !== 'string' || build.length > 128 ||
            (!paged && (typeof request !== 'string' || request.length < 1 || request.length > requestLimit)) ||
            !workflows.has(workflow))
            return Promise.resolve({ code: 'gee.worker.protocol' });

        completedPages = undefined;
        worksheetFault = undefined;
        correspondenceTiming = workflow === 'multivariate' && correspondenceTransferTimingEnabled()
            ? { id, workerWaitMs: 0, browserDigestMs: 0 } : undefined;
        return new Promise(complete => {
            let worker;
            try {
                if (workflow === 'competing-risk' && retainedCompetingRisk) {
                    worker = retainedCompetingRisk;
                    retainedCompetingRisk = undefined;
                } else if (workflow === 'manova' && retainedManova) {
                    worker = retainedManova;
                    retainedManova = undefined;
                } else worker = createWorker(workflow);
            }
            catch { complete({ code: 'gee.worker.startup' }); return; }
            const streaming = paged && workflow !== 'gee' && workflow !== 'competing-risk';
            const run = { id, build, worker, workflow, complete, pullPages, paged, streaming, next: 0, ready: false, fit: false, projected: false, phase: -1,
                pages: [], resultCharacters: 0, progress: 0, completedFitWork: 0 };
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
                        if (run.paged || run.workflow === 'competing-risk') advance(run);
                        run.bootstrap?.({ code: 'gee.worker.ready' });
                        return;
                    case 'input-accepted':
                        if (!run.paged || !run.ack || data.sequence !== run.next || run.inputComplete) { run.invalid(); return; }
                        run.next++;
                        run.ack.complete({ code: 'gee.worker.ready' });
                        run.ack = undefined;
                        advance(run);
                        return;
                    case 'fit':
                        if (!run.ready || run.fit || run.projected || run.paged && !run.inputComplete) { run.invalid(); return; }
                        run.fit = true;
                        if (run.paged || run.workflow === 'competing-risk') advance(run);
                        return;
                    case 'phase': {
                        const next = geePhases.indexOf(data.phase);
                        if ((!run.paged && !['gee', 'competing-risk'].includes(run.workflow)) || !run.ready || next <= run.phase ||
                            run.paged && !run.inputComplete) { run.invalid(); return; }
                        run.phase = next;
                        if (run.paged || run.workflow === 'competing-risk') advance(run);
                        return;
                    }
                    case 'fit-progress':
                        const regressionProgress = run.workflow === 'basic-regression';
                        if ((!regressionProgress && (run.workflow !== 'multivariate' && run.workflow !== 'psm' || !run.paged)) || !run.fit || run.fitFinished ||
                            !Number.isSafeInteger(data.completed) || data.completed <= run.completedFitWork ||
                            data.completed > 10000) { run.invalid(); return; }
                        run.completedFitWork = data.completed;
                        advance(run);
                        return;
                    case 'fit-finished':
                        if (!run.fit || run.fitFinished) { run.invalid(); return; }
                        run.fitFinished = true;
                        if (run.paged || run.workflow === 'competing-risk') advance(run);
                        return;
                    case 'projection':
                        if (!['competing-risk', 'manova'].includes(run.workflow) || !run.ready || run.fit || run.projected || run.streaming && !run.inputComplete) { run.invalid(); return; }
                        run.projected = true;
                        advance(run);
                        return;
                    case 'worksheet-result-ready':
                        if (!run.streaming || !run.inputComplete || !run.ready || run.total !== undefined ||
                            run.phase !== geePhases.indexOf('encode-start') || !Number.isInteger(data.total) ||
                            data.total < 1 || data.total > 1024) { run.invalid(); return; }
                        run.total = data.total;
                        run.nextResult = 0;
                        advance(run);
                        run.complete({ code: 'gee.worker.ok', pageCount: run.total, fitted: run.fit, ...(run.projected && { projected: true }) });
                        return;
                    case 'result-page':
                        if ((run.workflow !== 'competing-risk' && !run.paged) || run.paged && !run.inputComplete || !run.ready ||
                            (run.streaming ? !run.page || data.sequence !== run.nextResult : data.sequence !== run.pages.length) ||
                            !Number.isInteger(data.total) || data.total < 1 || data.total > 1024 ||
                            (run.total !== undefined && run.total !== data.total) ||
                            data.sequence >= data.total || data.final !== (data.sequence === data.total - 1) ||
                            typeof data.document !== 'string' || !data.document.length || data.document.length > documentLimit ||
                            (!run.streaming && run.resultCharacters + data.document.length > queuedResultCharacters)) { run.invalid(); return; }
                        run.total = data.total;
                        if (!run.streaming) run.resultCharacters += data.document.length;
                        advance(run);
                        if (run.streaming) {
                            const pending = run.page;
                            run.page = undefined;
                            run.nextResult++;
                            pending.complete({ code: 'gee.worker.ok', document: data.document });
                            if (data.final) stop(run, 'gee.worker.ok');
                        } else {
                            run.pages.push(data.document);
                            if (data.final) stop(run, 'gee.worker.ok', undefined, run.pages);
                        }
                        return;
                    case 'result':
                        if (!run.ready || run.paged || run.pages.length || typeof data.document !== 'string' || data.document.length < 1 ||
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
                workflow === 'normality' || workflow === 'manova' ? normalityTimeoutMs : timeoutMs);
            try { worker.postMessage({ version, id, build, request, workflow, ...(paged && { kind: 'gee-input-start' }),
                ...(correspondenceTiming && { correspondenceTiming: true }) }); }
            catch { stop(run, 'gee.worker.protocol'); }
        });
    }

    function beginGeeInput(id, build, workflow = 'gee') {
        if (!workflows.has(workflow)) return Promise.resolve({ code: 'gee.worker.protocol' });
        const result = start(id, build, null, workflow, true, true);
        const run = active;
        if (run?.id !== id || !run.paged || run.result) return result;
        run.result = result;
        return Promise.race([result, new Promise(resolve => {
            run.bootstrap = resolve;
            if (run.ready) resolve({ code: 'gee.worker.ready' });
        })]);
    }

    function appendGeeInput(id, sequence, page) {
        const run = active;
        if (run?.id !== id || !run.paged || !run.ready) return Promise.resolve({ code: 'gee.worker.protocol' });
        if (run.ack || run.inputComplete || sequence !== run.next || sequence >= 320 ||
            typeof page !== 'string' || page.length < 4 || page.length > 699052) {
            stop(run, 'gee.worker.protocol');
            return run.result;
        }
        return new Promise(complete => {
            run.ack = { complete };
            try { run.worker.postMessage({ version, id, build: run.build, kind: 'gee-input-fragment', sequence, page }); }
            catch { stop(run, 'gee.worker.protocol'); }
        });
    }

    function finishGeeInput(id, count) {
        const run = active;
        if (run?.id !== id || !run.paged || !run.ready) return Promise.resolve({ code: 'gee.worker.protocol' });
        if (run.ack || run.inputComplete || count !== run.next || count < 1) {
            stop(run, 'gee.worker.protocol');
            return run.result;
        }
        run.inputComplete = true;
        try { run.worker.postMessage({ version, id, build: run.build, kind: 'gee-input-complete', count }); }
        catch { stop(run, 'gee.worker.protocol'); }
        return run.result;
    }

    function cancel(id) {
        if (active?.id === id) stop(active, 'gee.worker.cancelled');
        if (completedPages?.id === id) completedPages = undefined;
        if (worksheetFault?.id === id) worksheetFault = undefined;
    }

    function takeResultPage(id, sequence) {
        const result = completedPages;
        if (result?.id !== id) return null;
        if (sequence !== result.next || sequence >= result.pages.length) {
            completedPages = undefined;
            return null;
        }
        const page = result.pages[sequence];
        result.pages[sequence] = null;
        if (++result.next === result.pages.length) completedPages = undefined;
        return page;
    }

    function takeWorksheetResultPage(id, sequence) {
        const run = active;
        if (run?.id !== id || !run.streaming || run.total === undefined)
            return Promise.resolve({ code: worksheetFault?.id === id ? worksheetFault.code : 'gee.worker.protocol' });
        if (run.page || sequence !== run.nextResult) {
            run.invalid();
            return Promise.resolve({ code: 'gee.worker.protocol' });
        }
        return new Promise(complete => {
            run.page = { complete };
            try { run.worker.postMessage({ version, id, build: run.build, kind: 'worksheet-result-next', sequence }); }
            catch { run.invalid(); }
        });
    }

    async function takeCorrespondenceResultPage(id, sequence) {
        const timing = correspondenceTiming?.id === id ? correspondenceTiming : undefined;
        const start = timing && performance.now();
        const reply = await takeWorksheetResultPage(id, sequence);
        if (timing) timing.workerWaitMs += performance.now() - start;
        // The large typed payload crosses direct WASM string interop without a JSON envelope.
        // The NUL prefix is reserved for transport status. A page cannot impersonate it.
        if (reply.code !== 'gee.worker.ok') return '\0' + reply.code;
        const digestStart = timing && performance.now();
        try {
            return await verifyCorrespondencePage(reply.document) ? reply.document : '\0gee.worker.protocol';
        } catch {
            return '\0gee.worker.protocol';
        } finally {
            if (timing) timing.browserDigestMs += performance.now() - digestStart;
        }
    }

    function publishCorrespondenceTransferTiming(id, summary) {
        const timing = correspondenceTiming;
        if (timing?.id !== id) return;
        correspondenceTiming = undefined;
        globalThis.dispatchEvent(new CustomEvent('beshstat:correspondence-transfer', {
            detail: { ...timing, pane: JSON.parse(summary) }
        }));
    }

    function releaseCompetingRisk() {
        retainedCompetingRisk?.terminate();
        retainedCompetingRisk = undefined;
    }

    function releaseManova() {
        retainedManova?.terminate();
        retainedManova = undefined;
    }

    return { start, beginGeeInput, appendGeeInput, finishGeeInput, takeResultPage, takeWorksheetResultPage,
        takeCorrespondenceResultPage, correspondenceTransferTimingEnabled, publishCorrespondenceTransferTiming,
        progress, cancel, releaseCompetingRisk, releaseManova };
}

export const { start, beginGeeInput, appendGeeInput, finishGeeInput, takeResultPage, takeWorksheetResultPage,
    takeCorrespondenceResultPage, correspondenceTransferTimingEnabled, publishCorrespondenceTransferTiming,
    progress, cancel, releaseCompetingRisk, releaseManova } = createGeeBackground();
