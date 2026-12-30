import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createCommandBridge} from '../wwwroot/js/ribbonCommands.mjs';
test('bootstrap does not add a readiness waiter without command APIs and swallows rejection',async()=>{
    const original=globalThis.Office;let calls=0;
    try {
        globalThis.Office={onReady(){calls++;throw Error('must not wait');}};
        await import('../wwwroot/js/ribbonCommands.mjs?without-command-api');assert.equal(calls,0);
        globalThis.Office={actions:{associate(){}},onReady(){calls++;return Promise.reject(Error('PRIVATE'));}};
        await import('../wwwroot/js/ribbonCommands.mjs?rejected-ready');await new Promise(r=>setImmediate(r));assert.equal(calls,1);
    } finally {globalThis.Office=original;}
});
function fixture(){
    const calls=[],handlers=new Map();let done=0;
    const scope={Office:{context:{requirements:{isSetSupported:()=>true}},actions:{associate:(n,f)=>handlers.set(n,f)},
        addin:{showAsTaskpane:async()=>calls.push('show')}}};
    const bridge=createCommandBridge(scope);
    return {scope,bridge,calls,handlers,event:{completed(){done++;}},get done(){return done;},reference:{invokeMethodAsync:async(_,id)=>{calls.push(id);return 'command.navigated';}}};
}
test('associations install once and every event completes without Excel or storage access',async()=>{
    const f=fixture();assert.equal(f.bridge.install(),true);f.bridge.install();assert.equal(f.handlers.size,55);
    f.bridge.bind('owner',f.reference);await f.bridge.ready('owner');
    for(const name of ['BeshAnova','BeshAncova','BeshKruskal','BeshDescriptive','BeshNormality','BeshAbout','BeshSettings','BeshLog','BeshHelp']) assert.equal(await f.handlers.get(name)(f.event),'command.navigated');
    assert.equal(f.done,9);assert.ok(f.calls.includes('method.Ancova'));assert.ok(f.calls.includes('method.NormalityTests'));assert.ok(f.calls.includes('method.OneWayANOVA'));assert.ok(f.calls.includes('method.KruskalWallisTest'));assert.ok(f.calls.includes('method.DescriptiveStatistics'));
});
test('Gaussian identity command selects its own Office GLM editor',async()=>{
    const f=fixture();f.bridge.install();f.bridge.bind('owner',f.reference);await f.bridge.ready('owner');
    assert.equal(await f.handlers.get('BeshGaussianIdentity')(f.event),'command.navigated');
    assert.deepEqual(f.calls,['show','method.GaussianIdentityGLM']);
    assert.equal(f.done,1);
});
for (const [action, method] of [['BeshDeming', 'DemingRegression'], ['BeshBlandAltman', 'BlandAltman'],
    ['BeshNegativeBinomial2', 'NegativeBinomial2GLM'], ['BeshBinomialGlm', 'BinomialGLM'], ['BeshGammaGlm', 'GammaGLM'],
    ['BeshZeroInflatedPoisson', 'ZeroInflatedPoissonRegression'], ['BeshKaplanMeier', 'KaplanMeierPlot'],
    ['BeshSurvivalLogRank', 'LogrankTest'], ['BeshCoxPh', 'CoxRegression'],
    ['BeshAalenJohansen', 'AalenJohansen'], ['BeshFineGray', 'FineGray'], ['BeshMmrm', 'MixedModelsForRepeatedMeasuresMMRM'],
    ['BeshLmm', 'LinearMixedModelsLMM']]) {
    test(`${method} ribbon command opens its own editor`, async () => {
        const f = fixture();
        assert.equal(f.bridge.install(), true);
        f.bridge.bind('agreement-owner', f.reference);
        await f.bridge.ready('agreement-owner');
        assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
        assert.deepEqual(f.calls, ['show', 'method.' + method]);
        assert.equal(f.done, 1);
    });
}
test('descriptive ribbon command opens the registered method without calculation or workbook calls',async()=>{
    const f=fixture();assert.equal(f.bridge.install(),true);f.bridge.bind('descriptive-owner',f.reference);await f.bridge.ready('descriptive-owner');
    assert.equal(await f.handlers.get('BeshDescriptive')(f.event),'command.navigated');
    assert.deepEqual(f.calls,['show','method.DescriptiveStatistics']);assert.equal(f.done,1);
    assert.equal(await f.bridge.invoke('method.ShapiroWilkTest',f.event),'command.invalid');assert.equal(f.done,2);
});
test('outlier ribbon command opens the registered method without calculation or workbook calls', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('outlier-owner', f.reference);
    await f.bridge.ready('outlier-owner');
    assert.equal(await f.handlers.get('BeshOutliers')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.UnivariateOutliers']);
    assert.equal(f.done, 1);
});
for (const [action, method] of [['BeshHomogeneity', 'HomogeneityOfVariance'], ['BeshSymmetry', 'Symmetry']]) {
    test(`${method} ribbon command opens its registered editor`, async () => {
        const f = fixture();
        assert.equal(f.bridge.install(), true);
        f.bridge.bind('assumption-owner', f.reference);
        await f.bridge.ready('assumption-owner');
        assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
        assert.deepEqual(f.calls, ['show', 'method.' + method]);
        assert.equal(f.done, 1);
    });
}
test('paired t-test ribbon command opens the paired editor without workbook access', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('paired-owner', f.reference);
    await f.bridge.ready('paired-owner');
    assert.equal(await f.handlers.get('BeshPairedTTest')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.PairedSingleSampleTTests']);
    assert.equal(f.done, 1);
});
test('Spearman ribbon command opens the paired rank editor without workbook access', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('spearman-owner', f.reference);
    await f.bridge.ready('spearman-owner');
    assert.equal(await f.handlers.get('BeshSpearman')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.SpearmanRankCorrelation']);
    assert.equal(f.done, 1);
});
for (const [action, method] of [['BeshKendall', 'KendallSRankCorrelation'], ['BeshTheilSen', 'TheilSenSimpleRegression']]) {
    test(method + ' ribbon command opens the registered paired editor without workbook access', async () => {
        const f = fixture();
        assert.equal(f.bridge.install(), true);
        f.bridge.bind('rank-owner', f.reference);
        await f.bridge.ready('rank-owner');
        assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
        assert.deepEqual(f.calls, ['show', 'method.' + method]);
        assert.equal(f.done, 1);
    });
}
test('Wilcoxon ribbon command opens the signed-rank editor without workbook access', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('wilcoxon-owner', f.reference);
    await f.bridge.ready('wilcoxon-owner');
    assert.equal(await f.handlers.get('BeshWilcoxon')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.WilcoxonSignedRankTest']);
    assert.equal(f.done, 1);
});
for (const [action, method] of [['BeshRepeatedMeasures', 'OneWayRepeatedMeasuresANOVA'], ['BeshFriedman', 'FriedmanTest']])
test(`${method} ribbon command opens the blocked editor without workbook access`, async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('blocked-owner', f.reference);
    await f.bridge.ready('blocked-owner');
    assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.' + method]);
    assert.equal(f.done, 1);
});
for (const [action, method] of [['BeshPassingBablok', 'PassingBablokRegression'], ['BeshIcc', 'IntraclassCorrelationCoefficients']]) {
    test(`${method} ribbon command opens the agreement editor without workbook access`, async () => {
        const f = fixture();
        assert.equal(f.bridge.install(), true);
        f.bridge.bind('agreement-owner', f.reference);
        await f.bridge.ready('agreement-owner');
        assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
        assert.deepEqual(f.calls, ['show', 'method.' + method]);
        assert.equal(f.done, 1);
    });
}
test('public sizing Ribbon commands route by all eight registered families', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('sizing-owner', f.reference);
    await f.bridge.ready('sizing-owner');
    for (const method of ['PairedTTest', 'UnpairedTTest', 'SingleProportion', 'IndependentProportions']) {
        assert.equal(await f.handlers.get('BeshSampleSize' + method)(f.event), 'command.navigated');
        assert.equal(f.calls.at(-1), 'method.' + method);
    }
    for (const [action, method] of [['LogRank', 'SSlogrank'], ['Cox', 'SScox'], ['Icc', 'SSicc'], ['BlandAltman', 'SSblandaltman']]) {
        assert.equal(await f.handlers.get('BeshSampleSize' + action)(f.event), 'command.navigated');
        assert.equal(f.calls.at(-1), 'method.' + method);
    }
    assert.equal(f.done, 8);
});
test('cold commands collapse to latest bounded intent and are consumed once',async()=>{
    const f=fixture();assert.equal(await f.bridge.invoke('options',f.event),'command.pending');await f.bridge.invoke('about',f.event);
    f.bridge.bind('owner',f.reference);await f.bridge.ready('owner');await f.bridge.ready('owner');
    assert.deepEqual(f.calls,['show','show','about']);assert.equal(f.done,2);
});
test('expired/disposed/old-owner intents never replay',async()=>{
    const f=fixture();let time=0;const b=createCommandBridge(f.scope,()=>time);await b.invoke('options');time=30001;
    b.bind('old',f.reference);await b.ready('old');assert.deepEqual(f.calls,['show']);
    b.bind('new',f.reference);b.unbind('old');await b.ready('new');await b.invoke('about');assert.ok(f.calls.includes('about'));
    b.unbind('new');b.bind('third',f.reference);await b.ready('third');assert.equal(f.calls.filter(c=>c==='about').length,1);
});
for(const id of ['export','method.LinearRegression','javascript:alert(1)','https://evil.example/','OPTIONS','',null])test('invalid/unavailable dispatch: '+id,async()=>{
    const f=fixture();const code=await f.bridge.invoke(id,f.event);assert.ok(['command.invalid','command.unavailable'].includes(code));assert.deepEqual(f.calls,[]);assert.equal(f.done,1);
});
test('unsupported requirement sets and missing APIs fail closed',async()=>{
    const f=fixture();f.scope.Office.context.requirements.isSetSupported=()=>false;
    assert.equal(await f.bridge.invoke('options',f.event),'command.host-unsupported');assert.deepEqual(f.calls,[]);
    const missing=createCommandBridge({});assert.equal(missing.install(),false);assert.equal(await missing.invoke('about'),'command.host-unsupported');
});
test('rejected show and rejected managed dispatch are truthful and complete',async()=>{
    const f=fixture();f.scope.Office.addin.showAsTaskpane=async()=>{throw Error('PRIVATE');};
    assert.equal(await f.bridge.invoke('about',f.event),'command.open-failed');assert.equal(f.done,1);
    f.scope.Office.addin.showAsTaskpane=async()=>{};f.bridge.bind('owner',{invokeMethodAsync(){throw Error('PRIVATE');}});await f.bridge.ready('owner');
    assert.equal(await f.bridge.invoke('about',f.event),'command.rejected');assert.equal(f.done,2);
});
test('rapid show completion cannot publish an older command',async()=>{
    const f=fixture();let release;f.scope.Office.addin.showAsTaskpane=()=>new Promise(r=>{release=r;});
    f.bridge.bind('owner',f.reference);await f.bridge.ready('owner');const first=f.bridge.invoke('options');
    const releaseFirst=release;const second=f.bridge.invoke('about');release();assert.equal(await second,'command.navigated');releaseFirst();
    assert.equal(await first,'command.superseded');assert.deepEqual(f.calls,['about']);
});

for (const [action, method] of [['BeshCochranQ', 'CochranSQTest'], ['BeshSkillingsMack', 'SkillingsMackTest']]) {
    test(method + ' ribbon command opens the blocked editor', async () => {
        const f = fixture();
        f.bridge.install();
        f.bridge.bind('blocked-owner', f.reference);
        await f.bridge.ready('blocked-owner');
        assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
        assert.deepEqual(f.calls, ['show', 'method.' + method]);
    });
}

test('ANCOVA ribbon command opens its dedicated editor without fitting or touching Excel', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('ancova-owner', f.reference);
    await f.bridge.ready('ancova-owner');
    assert.equal(await f.handlers.get('BeshAncova')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.Ancova']);
    assert.equal(f.done, 1);
});

test('linear model ribbon command opens the registered editor without running the fit', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('linear-model-owner', f.reference);
    await f.bridge.ready('linear-model-owner');
    assert.equal(await f.handlers.get('BeshLinearModel')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.MultipleLinearRegressionLM']);
    assert.equal(f.done, 1);
});

test('Poisson ribbon command opens the fixed family editor without running the fit', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('poisson-owner', f.reference);
    await f.bridge.ready('poisson-owner');
    assert.equal(await f.handlers.get('BeshPoissonLog')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.GeneralizedLinearModelsGLM']);
    assert.equal(f.done, 1);
});

test('GLM family contracts cannot invoke Office ribbon commands', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('glm-owner', f.reference);
    await f.bridge.ready('glm-owner');
    const deferred = ['glm.poisson', 'glm.gaussian', 'glm.binomial', 'glm.gamma', 'glm.nb2', 'glm.zip',
        'glm.negative-binomial', 'method.NegativeBinomialRegressionNB2'];
    for (const id of deferred) assert.equal(await f.bridge.invoke(id, f.event), 'command.invalid', id);
    assert.deepEqual(f.calls, []);
    assert.equal(f.done, deferred.length);
});

test('GEE command opens the working-correlation editor without fitting or touching Excel', async () => {
    const f = fixture();
    assert.equal(f.bridge.install(), true);
    f.bridge.bind('gee-owner', f.reference);
    await f.bridge.ready('gee-owner');
    assert.equal(await f.handlers.get('BeshGee')(f.event), 'command.navigated');
    assert.deepEqual(f.calls, ['show', 'method.GeneralizedEstimatingEquationsGEE']);
    assert.equal(f.done, 1);
});

for (const [action, method] of [['BeshMultinomial', 'MultinomialLogisticRegression'], ['BeshOrdinal', 'OrdinalLogisticRegression']]) {
    test(`${method} ribbon command opens its dedicated editor`, async () => {
        const f = fixture();
        assert.equal(f.bridge.install(), true);
        f.bridge.bind('logit-owner', f.reference);
        await f.bridge.ready('logit-owner');
        assert.equal(await f.handlers.get(action)(f.event), 'command.navigated');
        assert.deepEqual(f.calls, ['show', `method.${method}`]);
        assert.equal(f.done, 1);
    });
}
