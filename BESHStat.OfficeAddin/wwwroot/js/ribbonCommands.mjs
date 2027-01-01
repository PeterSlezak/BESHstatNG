// One shared runtime, no workbook calls, no storage queue, no untrusted URLs.
// Method actions remain available to previously sideloaded manifests.
const actions = Object.freeze({ BeshPkNca:'method.PkNca', BeshAnova:'method.OneWayANOVA', BeshAncova:'method.Ancova', BeshKruskal:'method.KruskalWallisTest', BeshDescriptive:'method.DescriptiveStatistics', BeshNormality:'method.NormalityTests',
    BeshOutliers:'method.UnivariateOutliers', BeshHomogeneity:'method.HomogeneityOfVariance', BeshSymmetry:'method.Symmetry', BeshPairedTTest:'method.PairedSingleSampleTTests', BeshSpearman:'method.SpearmanRankCorrelation',
    BeshKendall:'method.KendallSRankCorrelation', BeshTheilSen:'method.TheilSenSimpleRegression',
    BeshCochranQ:'method.CochranSQTest', BeshSkillingsMack:'method.SkillingsMackTest', BeshLinearModel:'method.MultipleLinearRegressionLM',
    BeshGee:'method.GeneralizedEstimatingEquationsGEE',
    BeshMultinomial:'method.MultinomialLogisticRegression',
    BeshOrdinal:'method.OrdinalLogisticRegression',
    BeshPoissonLog:'method.GeneralizedLinearModelsGLM',
    BeshGaussianIdentity:'method.GaussianIdentityGLM',
    BeshNegativeBinomial2:'method.NegativeBinomial2GLM',
    BeshBinomialGlm:'method.BinomialGLM',
    BeshGammaGlm:'method.GammaGLM',
    BeshZeroInflatedPoisson:'method.ZeroInflatedPoissonRegression',
    BeshKaplanMeier:'method.KaplanMeierPlot', BeshSurvivalLogRank:'method.LogrankTest',
    BeshCoxPh:'method.CoxRegression',
    BeshAalenJohansen:'method.AalenJohansen',
    BeshFineGray:'method.FineGray',
    BeshMmrm:'method.MixedModelsForRepeatedMeasuresMMRM',
    BeshLmm:'method.LinearMixedModelsLMM',
    BeshWilcoxon:'method.WilcoxonSignedRankTest', BeshRepeatedMeasures:'method.OneWayRepeatedMeasuresANOVA', BeshFriedman:'method.FriedmanTest',
    BeshTwoByTwo:'method.T2x2Table', BeshProportions:'method.Proportions', BeshRxC:'method.RxCTable', BeshMantelHaenszel:'method.MantelHaenszelTest',
    BeshPassingBablok:'method.PassingBablokRegression', BeshIcc:'method.IntraclassCorrelationCoefficients',
    BeshDeming:'method.DemingRegression', BeshBlandAltman:'method.BlandAltman',
    BeshSampleSizePairedTTest:'method.PairedTTest', BeshSampleSizeUnpairedTTest:'method.UnpairedTTest', BeshSampleSizeSingleProportion:'method.SingleProportion', BeshSampleSizeIndependentProportions:'method.IndependentProportions',
    BeshSampleSizeLogRank:'method.SSlogrank', BeshSampleSizeCox:'method.SScox', BeshSampleSizeIcc:'method.SSicc', BeshSampleSizeBlandAltman:'method.SSblandaltman',
    BeshAbout:'about', BeshHelp:'help', BeshSettings:'options', BeshLog:'diagnostics', BeshUnavailable:'export' });
const allowed = new Set(['analysis', ...Object.values(actions)]);
export function createCommandBridge(scope = globalThis, now = () => Date.now()) {
    let binding, pending, serial = 0, installed = false;
    const runtime = () => {
        const supported = (set,version) => { try { return scope.Office?.context?.requirements?.isSetSupported(set,version) === true; } catch { return false; } };
        return { excel: !!scope.Office?.context && supported('ExcelApi','1.1'), excel117:supported('ExcelApi','1.17'),
            addinCommands:supported('AddinCommands','1.1'), sharedRuntime:supported('SharedRuntime','1.1') };
    };
    const notify = code => { try { const e=scope.document?.getElementById('command-bootstrap-status'); if(e)e.textContent=code==='command.open-failed'?'Ribbon could not open the pane. Use Analyse.':''; } catch { } };
    async function deliver(intent) {
        pending = undefined;
        if (!binding?.ready || intent.expires < now() || intent.serial !== serial) return 'command.expired';
        try { return await binding.reference.invokeMethodAsync('Dispatch',intent.id); } catch { return 'command.rejected'; }
    }
    async function invoke(id, event, show = true) {
        try {
            if (!allowed.has(id)) return 'command.invalid';
            if (id === 'export') {
                if(binding?.ready) try { return await binding.reference.invokeMethodAsync('Dispatch',id); } catch { }
                return 'command.unavailable';
            }
            const caps = runtime();
            if (show && (!caps.excel || !caps.sharedRuntime || !caps.addinCommands || typeof scope.Office?.addin?.showAsTaskpane !== 'function')) return 'command.host-unsupported';
            const version = ++serial;
            const intent = {id, serial:version, expires:now()+30000};
            // A command cannot navigate unless its own open request succeeded.
            if (show) {
                try { await scope.Office.addin.showAsTaskpane(); } catch { notify('command.open-failed'); return 'command.open-failed'; }
            }
            if (version !== serial) return 'command.superseded';
            pending = intent;
            return binding?.ready ? await deliver(intent) : 'command.pending';
        } finally { try { event?.completed(); } catch { } }
    }
    function install() {
        if(installed || typeof scope.Office?.actions?.associate !== 'function')return false;
        for(const [name,id] of Object.entries(actions)) scope.Office.actions.associate(name,event=>invoke(id,event));
        installed=true;return true;
    }
    return { invoke, install, runtime,
        bind(owner, reference) { binding={owner,reference,ready:false}; return runtime(); },
        async ready(owner) { if(binding?.owner!==owner)return;binding.ready=true;if(pending)await deliver(pending); },
        unbind(owner) { if(binding?.owner===owner){binding=undefined;pending=undefined;serial++;} }
    };
}
const bridge = createCommandBridge();
export const bind = (owner,reference) => bridge.bind(owner,reference);
export const ready = owner => bridge.ready(owner);
export const unbind = owner => bridge.unbind(owner);
export function install() { return bridge.install(); }
export function showAbout() { const dialog=globalThis.document?.getElementById('about-panel'); if(dialog && !dialog.open)dialog.showModal(); }
// Hosts without the commands API keep the accepted single readiness waiter.
try { if(typeof globalThis.Office?.actions?.associate === 'function' && globalThis.Office?.onReady)
    Promise.resolve(globalThis.Office.onReady(()=>bridge.install())).catch(()=>{}); } catch { }
