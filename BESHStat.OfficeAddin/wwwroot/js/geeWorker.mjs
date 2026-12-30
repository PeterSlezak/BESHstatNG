const schema = 1;
const workflows = new Set(['gee', 'categorical-logit', 'basic-regression', 'normality', 'distribution', 'distribution-curve', 'blocked', 'survival', 'cox', 'mmrm', 'lmm', 'multivariate', 'ancova']);
const pagedOnly = new Set(['distribution', 'distribution-curve', 'multivariate', 'ancova']);
let used = false;
let input;

globalThis.addEventListener('message', async ({ data }) => {
    if (used) {
        if (!input) return;
        const { send, id, build, api, next, workflow } = input;
        const current = data?.version === schema && data.id === id && data.build === build;
        if (!current) { input = undefined; send('error', { code: 'gee.worker.protocol' }); return; }
        try {
            if (input.result) {
                const { sequence, total } = input.result;
                if (data.kind === 'worksheet-result-next' && data.sequence === sequence) {
                    const document = api.TakeWorksheetResultPage(sequence);
                    if (document.length) {
                        const final = sequence === total - 1;
                        if (final) {
                            input = undefined;
                            send('phase', { phase: 'encode-end' });
                        } else input.result.sequence++;
                        send('result-page', { sequence, total, document, final });
                        return;
                    }
                }
                input = undefined;
                send('error', { code: 'gee.worker.protocol' });
                return;
            }
            if (data.kind === 'gee-input-fragment' && data.sequence === next &&
                typeof data.page === 'string' && data.page.length <= 699052 && api.AppendGeeInput(next, data.page)) {
                input.next++;
                send('input-accepted', { sequence: next });
                return;
            }
            if (data.kind === 'gee-input-complete' && data.count === next && next > 0) {
                if (workflow === 'gee') {
                    input = undefined;
                    if (api.FinishGeeInput(next, id)) return;
                } else {
                    const total = api.FinishWorksheetInput(next, id, workflow);
                    if (total > 0) {
                        input.result = { sequence: 0, total };
                        send('worksheet-result-ready', { total });
                        return;
                    }
                }
            }
            input = undefined;
            send('error', { code: 'gee.worker.protocol' });
        }
        catch { input = undefined; send('error', { code: 'gee.worker.execution' }); }
        return;
    }
    used = true;
    const { id, version, request, build, workflow = 'gee', kind } = data ?? {};
    const paged = kind === 'gee-input-start';
    const send = (kind, fields) => globalThis.postMessage({ version: schema, id, kind, ...fields });
    if (version !== schema || typeof id !== 'string' || (!paged && (typeof request !== 'string' ||
        request.length < 1 || request.length > 24 * 1024 * 1024)) || typeof build !== 'string' ||
        (!workflows.has(workflow) || pagedOnly.has(workflow) && !paged)) {
        send('error', { code: 'gee.worker.protocol' });
        return;
    }

    let api;
    try {
        const { dotnet } = await import('../_framework/dotnet.js');
        const runtime = await dotnet.withApplicationEnvironment('Production').create();
        runtime.setModuleImports('beshstat.gee.worker', { fitEntered: () => send('fit'), fitFinished: () => send('fit-finished'),
            phase: phase => send('phase', { phase }),
            resultPage: (sequence, total, document) => send('result-page', { sequence, total, document, final: sequence === total - 1 }) });
        const exports = await runtime.getAssemblyExports('BESHStat.OfficeAddin');
        api = exports.BESHStat.OfficeAddin.Services.GeeWorkerEntry;
        const identity = api.BuildIdentity();
        if (identity !== build) { send('error', { code: 'gee.worker.version' }); return; }
        if (paged) input = { id, build, send, api, next: 0, workflow };
        send('ready', { build: identity });
    } catch {
        send('error', { code: 'gee.worker.startup' });
        return;
    }

    if (paged) return;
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
});
