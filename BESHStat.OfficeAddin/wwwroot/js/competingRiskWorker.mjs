// One worker-local Fine–Gray fit can serve subsequent profile projections.
const version = 1;
let runtime;
let busy = false;
let report;
let input;

async function load() {
    const { dotnet } = await import('../_framework/dotnet.js');
    const app = await dotnet.withApplicationEnvironment('Production').create();
    app.setModuleImports('beshstat.gee.worker', {
        fitEntered: () => report('fit'),
        fitFinished: () => report('fit-finished'),
        projectionEntered: () => report('projection'),
        phase: phase => report('phase', { phase }),
        resultPage: (sequence, total, document) =>
            report('result-page', { sequence, total, final: sequence === total - 1, document })
    });
    const exports = await app.getAssemblyExports('BESHStat.OfficeAddin');
    return exports.BESHStat.OfficeAddin.Services.GeeWorkerEntry;
}

globalThis.addEventListener('message', async ({ data }) => {
    if (input) {
        const { send, id, build, api, next } = input;
        try {
            if (data?.version === version && data.id === id && data.build === build) {
                if (data.kind === 'gee-input-fragment' && data.sequence === next && typeof data.page === 'string' &&
                    data.page.length <= 699052 && api.AppendGeeInput(next, data.page)) {
                    input.next++;
                    send('input-accepted', { sequence: next });
                    return;
                }
                if (data.kind === 'gee-input-complete' && data.count === next && next > 0) {
                    input = undefined;
                    if (!api.FinishCompetingRiskInput(next)) send('error', { code: 'gee.worker.protocol' });
                    return;
                }
            }
            input = undefined;
            send('error', { code: 'gee.worker.protocol' });
        } catch {
            input = undefined;
            send('error', { code: 'gee.worker.execution' });
        } finally {
            if (!input) { report = undefined; busy = false; }
        }
        return;
    }

    const { id, version: received, request, build, workflow, kind } = data ?? {};
    const paged = kind === 'gee-input-start';
    const send = (kind, fields) => globalThis.postMessage({ version, id, kind, ...fields });
    if (busy || received !== version || workflow !== 'competing-risk' || typeof id !== 'string' ||
        (!paged && (typeof request !== 'string' || request.length < 1 || request.length > 24 * 1024 * 1024)) || typeof build !== 'string') {
        send('error', { code: 'gee.worker.protocol' });
        return;
    }

    busy = true;
    report = send;
    try {
        let api;
        try { api = await (runtime ??= load()); }
        catch { send('error', { code: 'gee.worker.startup' }); return; }
        const identity = api.BuildIdentity();
        if (identity !== build) { send('error', { code: 'gee.worker.version' }); return; }
        if (paged) input = { id, build, send, api, next: 0 };
        send('ready', { build: identity });
        if (!paged && !api.RunCompetingRisk(request)) send('error', { code: 'gee.worker.protocol' });
    } catch {
        send('error', { code: 'gee.worker.execution' });
    } finally {
        if (!input) { report = undefined; busy = false; }
    }
});
