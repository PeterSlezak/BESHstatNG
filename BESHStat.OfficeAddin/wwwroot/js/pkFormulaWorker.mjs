const version = 1;
const buildPattern = /^1(?:\/[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}){3}$/i;

async function loadWasm() {
    const { dotnet } = await import('../_framework/dotnet.js');
    const runtime = await dotnet.withApplicationEnvironment('Development').create();
    const exports = await runtime.getAssemblyExports('BESHStat.OfficeAddin');
    return exports.BESHStat.OfficeAddin.Services.PkFormulaEntry;
}

export function listenForPkFormulas(scope, initialize = loadWasm) {
    let api;
    let build;
    let started = false;

    scope.addEventListener('message', async ({ data }) => {
        if (data?.version === version && data.kind === 'start' && !started) {
            started = true;
            try {
                api = await initialize();
                build = api.BuildIdentity();
                if (!buildPattern.test(build)) throw new Error();
                scope.postMessage({ version, kind: 'ready', build });
            } catch {
                scope.postMessage({ version, kind: 'failed' });
            }
            return;
        }
        if (!api || data?.version !== version || data?.build !== build || data?.kind !== 'invoke' ||
            !Number.isSafeInteger(data.id) || typeof data.request !== 'string' || data.request.length > 24 * 1024 * 1024) {
            scope.postMessage({ version, kind: 'failed' });
            return;
        }
        try {
            const response = api.Dispatch(data.request);
            scope.postMessage({ version, kind: 'reply', build, id: data.id, response });
        } catch {
            scope.postMessage({ version, kind: 'failed' });
        }
    });
}

if (typeof WorkerGlobalScope !== 'undefined' && globalThis instanceof WorkerGlobalScope)
    listenForPkFormulas(globalThis);
