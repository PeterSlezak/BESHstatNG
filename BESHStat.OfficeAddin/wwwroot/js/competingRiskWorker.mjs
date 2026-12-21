// One worker-local Fine–Gray fit can serve subsequent profile projections.
const version = 1;
let runtime;
let busy = false;
let report;

async function load() {
    const { dotnet } = await import('../_framework/dotnet.js');
    const app = await dotnet.withApplicationEnvironment('Production').create();
    app.setModuleImports('beshstat.gee.worker', {
        fitEntered: () => report('fit'),
        fitFinished: () => report('fit-finished'),
        projectionEntered: () => report('projection')
    });
    const exports = await app.getAssemblyExports('BESHStat.OfficeAddin');
    return exports.BESHStat.OfficeAddin.Services.GeeWorkerEntry;
}

globalThis.addEventListener('message', async ({ data }) => {
    const { id, version: received, request, build, workflow } = data ?? {};
    const send = (kind, fields) => globalThis.postMessage({ version, id, kind, ...fields });
    if (busy || received !== version || workflow !== 'competing-risk' || typeof id !== 'string' ||
        typeof request !== 'string' || request.length < 1 || request.length > 24 * 1024 * 1024 || typeof build !== 'string') {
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
        send('ready', { build: identity });
        const document = api.RunCompetingRisk(request);
        if (document.length === 0) send('error', { code: 'gee.worker.protocol' });
        else send('result', { document });
    } catch {
        send('error', { code: 'gee.worker.execution' });
    } finally {
        report = undefined;
        busy = false;
    }
});
