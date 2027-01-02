import { readFile } from 'node:fs/promises';
import { runInNewContext } from 'node:vm';
import { startPcoaFormulaWorker } from '../wwwroot/js/pcoaFormulaWorker.mjs';
import assert from 'node:assert/strict';
import test from 'node:test';
import { nativeBacking, usesEqualPlotUnits, validNativeScatter } from '../wwwroot/js/worksheetNativeCharts.mjs';

import { validateProductionPlan } from '../wwwroot/js/productionWriter.mjs';

const script = await readFile(new URL('../wwwroot/js/pcoaFunctions.js', import.meta.url), 'utf8');
const inventory = JSON.parse(await readFile(new URL('../wwwroot/pcoa-functions.json', import.meta.url), 'utf8'));

function fixture({ localStorage, loadRuntime, holdReply } = {}) {
    const associates = new Map(), workers = [], timers = new Map();
    let nextTimer = 0;
    class FakeWorker {
        constructor(url, options) {
            this.url = url;
            this.options = options;
            const ordinal = workers.push(this) - 1;
            if (loadRuntime) startPcoaFormulaWorker({
                addEventListener: (_, listener) => { this.receive = listener; },
                postMessage: data => {
                    this.outbound.push(data);
                    if (!holdReply?.(data)) this.deliver(data);
                }
            }, () => loadRuntime(ordinal), callback => this.jobs.push(callback));
        }
        events = new Map();
        sent = [];
        outbound = [];
        jobs = [];
        addEventListener(name, fn) { this.events.set(name, fn); }
        postMessage(data) {
            this.sent.push(data);
            if (this.receive) this.receive({ data });
            else if (this.sent.length === 1) this.deliver({ version: 1, generation: data.generation, kind: 'ready' });
        }
        deliver(data) { this.events.get('message')({ data }); }
        drain() { return this.jobs.shift()?.(); }
        reply(index, response) {
            this.events.get('message')({ data: { version: 1, id: this.sent[index].id, generation: this.sent[index].generation, reply: JSON.stringify(response) } });
        }
        terminate() { this.closed = true; }
    }
    class ExcelError { constructor(code) { this.code = code; } }
    const environment = {
        CustomFunctions: { Error: ExcelError, associate(name, fn) { associates.set(name, fn); } },
        Worker: FakeWorker, URL, location: { href: 'https://localhost:7141/' }, localStorage,
        setTimeout(callback, delay) { const id = ++nextTimer; timers.set(id, { callback, delay }); return id; },
        clearTimeout(id) { timers.delete(id); }
    };
    runInNewContext(script, environment);
    return { associates, workers, environment, timers };
}

test('PCoA association cold start and workbook runtime identity', async () => {
    const { associates, workers, environment } = fixture();
    assert.equal(workers.length, 0);
    assert.deepEqual([...associates.keys()], inventory.functions.map(fn => fn.id));
    runInNewContext(script, environment);
    assert.equal(associates.size, 8);
    const fit = associates.get('MULTI.PCOAFIT')([[0, 1], [1, 0]], null, null, {});
    assert.equal(workers.length, 1);
    const worker = workers[0];
    assert.equal(worker.url.pathname, '/js/pcoaFormulaWorker.mjs');
    assert.equal(worker.options.type, 'module');
    assert.deepEqual(JSON.parse(worker.sent[0].packet), { version: 1, operation: 'fit', args: [[[0,1],[1,0]], null, null] });
    const handle = 'PCOA:0123456789abcdef0123456789abcdef';
    worker.reply(0, { version: 1, offer: handle });
    assert.equal(await fit, handle);
    assert.equal(worker.sent[1].kind, "accept");
    const query = associates.get('MULTI.PCOAEIGEN')(handle, 'original', {});
    worker.reply(2, { version: 1, value: [['Axis', 'Eigenvalue'], [1, 0.5]] });
    assert.equal(JSON.stringify(await query), JSON.stringify([['Axis', 'Eigenvalue'], [1, 0.5]]));
    assert.equal(workers.length, 1);
    assert.equal(fixture().workers.length, 0);
});

test('PCoA association cancellation discards late handles and resets on worker error', async () => {
    const { associates, workers } = fixture();
    const fit = associates.get('MULTI.PCOAFIT'), invocation = {};
    const cancelled = fit([[0, 1], [1, 0]], invocation);
    invocation.onCanceled();
    assert.equal((await cancelled).code, '#N/A');
    workers[0].reply(0, { version: 1, offer: 'PCOA:0123456789abcdef0123456789abcdef' });
    assert.equal(workers[0].sent[1].kind, 'cancel');
    assert.equal(workers[0].sent.length, 2);
    const pending = fit([[0, 2], [2, 0]], {});
    workers[0].events.get('error')();
    assert.equal((await pending).code, '#N/A');
    assert.equal(workers[0].closed, true);
    const retry = fit([[0, 2], [2, 0]], {});
    workers[1].reply(0, { version: 1, offer: 'PCOA:fedcba9876543210fedcba9876543210' });
    assert.equal(await retry, 'PCOA:fedcba9876543210fedcba9876543210');
});

test('PCoA association preserves native errors and rejects malformed spills', async () => {
    const { associates, workers } = fixture();
    const call = associates.get('MULTI.PCOA')([[0, { code: '#REF!' }], [1, 0]], {});
    assert.deepEqual(JSON.parse(workers[0].sent[0].packet).args[0][0][1], { excelError: '#REF!' });
    workers[0].reply(0, { version: 1, error: '#REF!' });
    assert.equal((await call).code, '#REF!');
    const malformed = associates.get('MULTI.PCOA')([[0, 1], [1, 0]], {});
    workers[0].reply(1, { version: 1, value: [[1, 2], [3]] });
    assert.equal((await malformed).code, '#VALUE!');
});

test('PCoA native worksheet map and Shepard plot use equal units', () => {
    assert.equal(usesEqualPlotUnits({ renderer: 'office.xy', artifactId: 'pcoa-map' }), true);
    assert.equal(usesEqualPlotUnits({ renderer: 'office.xy', artifactId: 'pcoa-shepard' }), true);
    assert.equal(usesEqualPlotUnits({ renderer: 'office.xy', artifactId: 'pcoa-scree' }), false);
});

test('PC5 cancels before preference startup completes', async () => {
    const { associates, workers, timers } = fixture({ localStorage: {} });
    const invocation = {};
    const promise = associates.get('MULTI.PCOA')([[0, 1], [1, 0]], invocation);
    assert.equal(typeof invocation.onCanceled, 'function');
    invocation.onCanceled();
    assert.equal((await promise).code, '#N/A');
    assert.equal(workers.length, 0);
    assert.equal(timers.size, 0);
});

test('PC5 cancelled calls release all slots and timers before replies', async () => {
    const { associates, workers, timers } = fixture();
    const direct = associates.get('MULTI.PCOA');
    const obsolete = [];
    for (let i = 0; i < 16; i++) {
        const invocation = {};
        obsolete.push(direct([[0, i + 1], [i + 1, 0]], invocation));
        invocation.onCanceled();
    }
    assert.equal(timers.size, 0);
    const fresh = direct([[0, 2], [2, 0]], {});
    const worker = workers[0];
    const last = worker.sent.findLastIndex(message => typeof message.packet === 'string');
    worker.reply(last, { version: 1, value: [[1, -1], [2, 1]] });
    assert.equal(JSON.stringify(await fresh), '[[1,-1],[2,1]]');
    const old = worker.sent.findIndex(message => typeof message.packet === 'string');
    worker.reply(old, { version: 1, value: [['stale']] });
    assert.ok((await Promise.all(obsolete)).every(error => error.code === '#N/A'));
    assert.equal(timers.size, 0);
});

test('PC5 rejects both branches of a contradictory reply', async () => {
    const { associates, workers } = fixture();
    const direct = associates.get('MULTI.PCOA')([[0, 1], [1, 0]], {});
    workers[0].reply(0, { version: 1, error: '#REF!', value: [['stale']] });
    assert.equal((await direct).code, '#VALUE!');
});
test('PC5 all associations dispatch with exact types and reject replaced worker replies', async () => {
    const { associates, workers, timers } = fixture();
    const handle = 'PCOA:0123456789abcdef0123456789abcdef';
    const inputs = [
        ['MULTI.PCOAFIT', 'fit', [[[0,1],[1,0]]]],
        ['MULTI.PCOA', 'scores-direct', [[[0,1],[1,0]], null, 0]],
        ['MULTI.PCOASUMMARY', 'summary', [handle]],
        ['MULTI.PCOAEIGEN', 'eigen', [handle, 'original']],
        ['MULTI.PCOASCORES', 'scores', [handle, 'positive', false]],
        ['MULTI.PCOAMATRIX', 'matrix', [handle, 'fitted', false]],
        ['MULTI.PCOAPAIRS', 'pairs', [handle]],
        ['MULTI.PCOAVECTORS', 'vectors', [handle, [[1],[2]], false]]
    ];
    const calls = inputs.map(([id,, args]) => associates.get(id)(...args, {}));
    const first = workers[0];
    first.events.get('message')({ data: { version: 1, generation: 1, id: '999', reply: '{"version":1,"value":[["unsolicited"]]}' } });
    for (let i = 0; i < inputs.length; i++) {
        const { operation, args } = JSON.parse(first.sent[i].packet);
        assert.equal(operation, inputs[i][1]);
        assert.deepEqual(args, inputs[i][2]);
        first.reply(i, i === 0 ? { version: 1, offer: handle } : { version: 1, value: [[1, false, '', 'Group']] });
    }
    assert.equal(await calls[0], handle);
    assert.ok((await Promise.all(calls.slice(1))).every(value => JSON.stringify(value) === '[[1,false,"","Group"]]'));
    first.reply(0, { version: 1, offer: handle });
    assert.equal(first.sent.filter(packet => packet.kind === 'accept').length, 1);

    const locate = associates.get('MULTI.PCOASUMMARY');
    const obsolete = locate(handle, {});
    first.events.get('messageerror')();
    assert.equal((await obsolete).code, '#N/A');
    const current = locate(handle, {});
    const next = workers[1];
    const [request] = next.sent;
    first.events.get('message')({ data: { version: 1, generation: request.generation, id: request.id, reply: '{"version":1,"value":[["stale"]]}' } });
    next.events.get('message')({ data: { version: 1, generation: request.generation - 1, id: request.id, reply: '{"version":1,"value":[["stale"]]}' } });
    next.reply(0, { version: 1, error: '#N/A' });
    assert.equal((await current).code, '#N/A');
    assert.equal(timers.size, 0);
});

test('PC5 worker startup and queued cancellation with managed boundary stand-in', async () => {
    const queue = [], messages = [], dispatch = [], accepted = [], cancelled = [];
    let receive, startHost, enteredStartup;
    const startup = new Promise(resolve => { startHost = resolve; });
    const running = new Promise(resolve => { enteredStartup = resolve; });
    const scope = {
        addEventListener(_name, listener) { receive = listener; },
        postMessage(message) { messages.push(message); }
    };
    startPcoaFormulaWorker(scope, async () => {
        enteredStartup();
        await startup;
        return {
            Dispatch(packet, id) { dispatch.push([id, packet]); if (packet === 'fault') throw new Error('injected'); return packet; },
            Cancel(id) { cancelled.push(id); },
            Accept(id, offer) { accepted.push([id, offer]); }
        };
    }, callback => queue.push(callback));
    const send = (kind, id, fields = {}, generation = 1) => receive({ data: { version: 1, generation, id, kind, ...fields } });
    send('run', '1', { packet: 'obsolete' });
    const first = queue.shift()();
    await running;
    send('cancel', '1');
    send('run', '2', { packet: 'old generation' }, 2);
    send('run', '3', { packet: 'current' });
    send('run', '4', { packet: 'fault' });
    startHost();
    await first;
    assert.deepEqual(dispatch, [['3', 'current']]);
    assert.deepEqual(messages[0], { version: 1, generation: 1, kind: 'ready' });
    assert.equal(messages[1].reply, 'current');
    await queue.shift()();
    assert.equal(messages[2].fault, true);
    send('accept', '3', { offer: 'handle' });
    send('cancel', '4');
    assert.deepEqual(accepted, [['3', 'handle']]);
    assert.deepEqual(cancelled, ['4']);
});

test('PC7 worksheet validator accepts a full PCoA overlay and retains other chart bounds', () => {
    const series = Array.from({ length: 48 }, (_, index) => ({
        name: 'Descriptor ' + (index + 1), color: '#113355', connect: true, markers: false, dashed: false,
        x: [0, 1], y: [0, 1], legend: true
    }));
    const scatter = { xTitle: 'Positive axis 1', yTitle: 'Positive axis 2',
        xMinimum: -1, xMaximum: 2, yMinimum: -1, yMaximum: 2, series };
    assert.equal(validNativeScatter(scatter, 'pcoa-map'), true);
    assert.equal(validNativeScatter(scatter, 'pca-scores'), false);
    assert.equal(validNativeScatter({ ...scatter, series: [...series, series[0]] }, 'pcoa-map'), false);
});

test('PC8 Shepard native backing compacts and links every pair and identity endpoint', () => {
    const n = 4950;
    const values = Array.from({ length: n }, (_, i) => i / n);
    const scatter = { xTitle: 'Effective distance', yTitle: 'Fitted distance', helperPositions: 9910,
        series: [
            { name: 'Object pairs', x: values, y: values.slice(), markers: true, connect: false },
            { name: 'Identity line', x: [0, 1], y: [0, 1], markers: false, connect: true }
        ] };
    const plot = { artifactId: 'pcoa-shepard', renderer: 'office.xy', scatter, description: 'Pairs and identity' };
    const backing = nativeBacking(plot, 5, 6, { tables: [] });
    assert.ok(backing);
    assert.equal(backing.values.length * backing.values[0].length, 9910);
    for (const [index, source] of backing.sources.entries()) {
        const from = source.x.startRow - backing.bounds.startRow;
        const to = source.x.endRow - backing.bounds.startRow + 1;
        assert.deepEqual(backing.values.slice(from, to).map(row => row[0]), scatter.series[index].x);
        assert.deepEqual(backing.values.slice(from, to).map(row => row[1]), scatter.series[index].y);
    }
});

test('PC8 production writer admits only the recognized four-chart PCoA bundle', async () => {
    const plan = JSON.parse(await readFile(new URL('../../tests/office-contracts/fixtures/output-plans/mixed-zero.json', import.meta.url), 'utf8'));
    Object.assign(plan.target, { worksheetName: 'Input', destination: 0 });
    for (const table of plan.tables) table.autoFit = false;
    plan.tables[0].artifactId = 'pcoa-summary';
    const plots = ['pcoa-map', 'pcoa-scree', 'pcoa-cumulative', 'pcoa-shepard'].map((artifactId, i) => ({
        artifactId, caption: artifactId, description: 'Linked numerical backing',
        artifactScoped: true, placement: 2, allowStaticImage: false, renderer: 'office.xy',
        width: 720, height: 230, svg: '',
        bounds: { startRow: 500 + i * 21, endRow: 519 + i * 21, startColumn: 3, endColumn: 18 },
        chartProbe: { code: 'workbook.ok', native: true, image: true, legendEntries: true },
        scatter: { xTitle: 'Axis', yTitle: 'Value', xMinimum: 0, xMaximum: 2, yMinimum: 0, yMaximum: 2,
            displayTitle: true, showLegend: false, helperPositions: 8,
            series: [{ name: 'Values', color: '#113355', connect: true, markers: false, dashed: false, x: [0, 1], y: [0, 1] }] }
    }));
    const intent = { planIdentity: 'pcoa-plan', targetIdentity: 'pcoa-target', workbookIdentity: 'workbook',
        worksheetIdentity: 'sheet-1', worksheetName: 'Input', destination: 0, startRow: plan.target.startRow,
        startColumn: plan.target.startColumn, reservations: [], guards: plots.map(plot => plot.bounds),
        regions: [...plan.tables, ...plots].map(item => ({ artifactId: item.artifactId, bounds: item.bounds, mayMutate: true })) };
    assert.doesNotThrow(() => validateProductionPlan(plan, intent, plots));
    plan.tables[0].artifactId = intent.regions[0].artifactId = 'unrelated-summary';
    assert.throws(() => validateProductionPlan(plan, intent, plots), /output.rejected/);
});

const pc9Data = [[0, 1], [1, 0]];
const pc9Values = [[1, -0.5], [2, 0.5]];

function controlledStartup(first) {
    const loads = [], dispatches = [];
    const scope = fixture({ loadRuntime: ordinal => {
        loads.push(ordinal);
        return ordinal === 0 ? first.promise : Promise.resolve({
            Dispatch(packet, id) { dispatches.push([ordinal, id, JSON.parse(packet).operation]); return JSON.stringify({ version: 1, value: pc9Values }); },
            Cancel() {},
            Accept() {}
        });
    } });
    return { ...scope, loads, dispatches, direct: scope.associates.get('MULTI.PCOA') };
}

test('PC9 first retry succeeds after cancelled startup rejects', async () => {
    const startup = Promise.withResolvers();
    const { direct, workers, timers, loads, dispatches } = controlledStartup(startup);
    const invocation = {};
    const cancelled = direct(pc9Data, invocation);
    const loading = workers[0].drain();
    assert.deepEqual(loads, [0]);
    invocation.onCanceled();
    assert.equal((await cancelled).code, '#N/A');
    startup.reject(new Error('controlled loader rejection'));
    await loading;
    assert.equal(timers.size, 0);
    const retry = direct(pc9Data, {});
    await workers.at(-1).drain();
    const outcome = await retry;
    assert.equal(JSON.stringify(outcome), JSON.stringify(pc9Values), 'First retry must complete with values.');
    assert.deepEqual(loads, [0, 1]);
    assert.deepEqual(dispatches, [[1, '2', 'scores-direct']]);
    assert.equal(workers[0].closed, true);
    assert.equal(timers.size, 0);
});

test('PC9 first retry replaces a never-settling startup', async () => {
    const startup = Promise.withResolvers();
    const { direct, workers, timers, loads, dispatches } = controlledStartup(startup);
    let completions = 0;
    const stalled = direct(pc9Data, {}).then(value => { completions++; return value; });
    const old = workers[0];
    const loading = old.drain();
    const savedTimers = [...timers.values()];
    assert.equal(savedTimers[0].delay, 45000);
    savedTimers[0].callback();
    assert.equal((await stalled).code, '#N/A');
    const retry = direct(pc9Data, {}).then(value => { completions++; return value; });
    assert.equal(workers.length, 2, 'First retry must create a new worker while the old loader is still unresolved.');
    await workers[1].drain();
    assert.equal(JSON.stringify(await retry), JSON.stringify(pc9Values));
    assert.deepEqual(loads, [0, 1]);
    const upcoming = direct(pc9Data, {}).then(value => { completions++; return value; });
    for (const { callback } of savedTimers) callback();
    startup.resolve({
        Dispatch() { return JSON.stringify({ version: 1, value: [['obsolete']] }); },
        Cancel() {}, Accept() {}
    });
    await loading;
    assert.ok(old.outbound.some(message => message.kind === 'ready'));
    assert.ok(old.outbound.some(message => message.reply?.includes('obsolete')));
    old.events.get('error')();
    await workers[1].drain();
    assert.equal(JSON.stringify(await upcoming), JSON.stringify(pc9Values));
    assert.deepEqual(dispatches, [[1, '2', 'scores-direct'], [1, '3', 'scores-direct']]);
    assert.equal(completions, 3);
    assert.equal(timers.size, 0);
});

test('PC9 healthy runtime keeps accepted handles after separate cancellation and timeout', async () => {
    const startup = Promise.withResolvers();
    const held = new Set(['3', '4']);
    const { associates, workers, timers } = fixture({
        loadRuntime: () => { loads++; return startup.promise; },
        holdReply: data => held.has(data.id)
    });
    let loads = 0, completions = 0;
    const offers = new Map(), handles = new Set(), dispatches = [], accepts = [];
    const submit = (name, ...args) => associates.get('MULTI.' + name)(...args)
        .then(value => { completions++; return value; });
    const first = submit('PCOAFIT', pc9Data, {});
    const companion = submit('PCOA', pc9Data, {});
    const worker = workers[0];
    const loading = worker.drain();
    assert.equal(loads, 1);
    const startupTimer = [...timers.values()].at(1).callback;
    startup.resolve({
        Dispatch(packet, id) {
            const { operation, args } = JSON.parse(packet);
            dispatches.push([id, operation]);
            if (operation === 'fit') {
                const offer = 'PCOA:' + id.padStart(32, '0');
                offers.set(id, offer);
                return JSON.stringify({ version: 1, offer });
            }
            return JSON.stringify(operation === 'scores-direct' || handles.has(args[0])
                ? { version: 1, value: pc9Values } : { version: 1, error: '#N/A' });
        },
        Cancel(id) { offers.delete(id); },
        Accept(id, offer) {
            assert.equal(offers.get(id), offer);
            offers.delete(id);
            handles.add(offer);
            accepts.push(id);
        }
    });
    await loading;
    const handle = await first;
    assert.equal(handle, 'PCOA:00000000000000000000000000000001');
    await worker.drain();
    assert.equal(JSON.stringify(await companion), JSON.stringify(pc9Values));
    assert.equal(timers.size, 0);

    const invocation = {};
    const cancelled = submit('PCOAFIT', pc9Data, invocation);
    await worker.drain();
    assert.equal(offers.size, 1);
    invocation.onCanceled();
    assert.equal((await cancelled).code, '#N/A');
    worker.deliver(worker.outbound.find(data => data.id === '3'));
    assert.equal(offers.size, 0);

    const slow = submit('PCOAFIT', pc9Data, {});
    await worker.drain();
    assert.equal(offers.size, 1);
    const [timer] = timers.values();
    timer.callback();
    assert.equal((await slow).code, '#N/A');
    worker.deliver(worker.outbound.find(data => data.id === '4'));
    assert.equal(offers.size, 0);
    startupTimer();
    assert.equal(worker.closed, undefined);
    const getter = submit('PCOAEIGEN', handle, 'original', {});
    await worker.drain();
    assert.equal(JSON.stringify(await getter), JSON.stringify(pc9Values));
    assert.deepEqual(accepts, ['1']);
    assert.deepEqual(dispatches, [['1', 'fit'], ['2', 'scores-direct'], ['3', 'fit'], ['4', 'fit'], ['5', 'eigen']]);
    assert.deepEqual([...handles], [handle]);
    assert.equal(loads, 1);
    assert.equal(workers.length, 1);
    assert.equal(completions, 5);
    assert.equal(timers.size, 0);
});

test('PC9 empty startup times out and its late rejection leaves the replacement intact', async () => {
    const startup = Promise.withResolvers();
    const { direct, workers, timers, loads, dispatches } = controlledStartup(startup);
    const invocation = {};
    const cancelled = direct(pc9Data, invocation);
    const old = workers[0];
    const loading = old.drain();
    invocation.onCanceled();
    assert.equal((await cancelled).code, '#N/A');
    assert.equal(timers.size, 1, 'Startup remains bounded when its only caller cancels.');
    const [startupTimer] = timers.values();
    assert.equal(startupTimer.delay, 45000);
    startupTimer.callback();
    assert.equal(old.closed, true);
    assert.equal(timers.size, 0);

    const retry = direct(pc9Data, {});
    assert.equal(workers.length, 2);
    await workers[1].drain();
    assert.equal(JSON.stringify(await retry), JSON.stringify(pc9Values));
    const newRequest = direct(pc9Data, {});
    startup.reject(new Error('late obsolete rejection'));
    await loading;
    assert.ok(old.outbound.some(message => message.kind === 'startup-failed'));
    startupTimer.callback();
    await workers[1].drain();
    assert.equal(JSON.stringify(await newRequest), JSON.stringify(pc9Values));
    assert.deepEqual(loads, [0, 1]);
    assert.deepEqual(dispatches, [[1, '2', 'scores-direct'], [1, '3', 'scores-direct']]);
    assert.equal(workers[1].closed, undefined);
    assert.equal(timers.size, 0);
});
