const schema = 1;
const workflows = new Set(['gee', 'categorical-logit', 'basic-regression', 'normality', 'blocked', 'survival', 'cox', 'mmrm', 'lmm']);
let used = false;

globalThis.addEventListener('message', async ({ data }) => {
    if (used) return;
    used = true;
    const { id, version, request, build, workflow = 'gee' } = data ?? {};
    const send = (kind, fields) => globalThis.postMessage({ version: schema, id, kind, ...fields });
    if (version !== schema || typeof id !== 'string' || typeof request !== 'string' ||
        request.length < 1 || request.length > 24 * 1024 * 1024 || typeof build !== 'string' ||
        !workflows.has(workflow)) {
        send('error', { code: 'gee.worker.protocol' });
        return;
    }

    let api;
    try {
        const { dotnet } = await import('../_framework/dotnet.js');
        const runtime = await dotnet.withApplicationEnvironment('Production').create();
        runtime.setModuleImports('beshstat.gee.worker', { fitEntered: () => send('fit'), fitFinished: () => send('fit-finished') });
        const exports = await runtime.getAssemblyExports('BESHStat.OfficeAddin');
        api = exports.BESHStat.OfficeAddin.Services.GeeWorkerEntry;
        const identity = api.BuildIdentity();
        if (identity !== build) { send('error', { code: 'gee.worker.version' }); return; }
        send('ready', { build: identity });
    } catch {
        send('error', { code: 'gee.worker.startup' });
        return;
    }

    try {
        const document = workflow === 'gee' ? api.Run(request)
            : workflow === 'categorical-logit' ? api.RunCategoricalLogit(request)
            : workflow === 'normality' ? api.RunNormality(request)
            : workflow === 'blocked' ? api.RunBlocked(request)
            : workflow === 'survival' ? api.RunSurvival(request)
            : workflow === 'cox' ? api.RunCox(request)
            : workflow === 'mmrm' ? api.RunMmrm(request)
            : workflow === 'lmm' ? api.RunLmm(request)
            : api.RunBasicRegression(request);
        if (document.length === 0) send('error', { code: 'gee.worker.protocol' });
        else send('result', { document });
    }
    catch { send('error', { code: 'gee.worker.execution' }); }
}, { once: true });
