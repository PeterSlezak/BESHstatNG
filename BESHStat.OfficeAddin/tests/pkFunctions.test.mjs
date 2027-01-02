import { readFileSync } from 'node:fs';
import { strict as assert } from 'node:assert';
import { randomUUID } from 'node:crypto';
import { test } from 'node:test';
import { createContext, runInContext } from 'node:vm';
import { listenForPkFormulas } from '../wwwroot/js/pkFormulaWorker.mjs';

const read = path => readFileSync(new URL(path, import.meta.url), 'utf8');
const registration = read('../wwwroot/js/pkFunctions.js');
const manifest = read('../manifest-dev.xml');
const build = '1/00000000-0000-0000-0000-000000000001/00000000-0000-0000-0000-000000000002/00000000-0000-0000-0000-000000000003';
const header = ['Endpoint', 'Value', 'Unit', 'Status', 'Tail'];
const scientificNames = ['Cmax', 'Tmax', 'Clast', 'Tlast', 'AUCt', 'AUMCt', 'MRTt', 'Lambdaz', 'Thalf',
    'AUCi', 'AUMCi', 'MRTi', 'CL', 'Vd', 'Clast_pre', 'AUCi_pre', 'AUMCi_pre', 'MRTi_pre', 'CL_pre', 'Vd_pre', 'NCA', 'PARAMS'];
const profile = [[[0], [1], [2], [3], [4]], [[16], [8], [4], [2], [1]]];
const handle = n => 'NCA:1:' + String(n).padStart(32, '0');
const spill = name => JSON.parse(read('./fixtures/pk-params-spills.json'))[name];
const display = response => response.value.map(row => row.map(cell => cell === null ? '' : cell));
const plain = result => JSON.parse(JSON.stringify(result));
const eventTurn = () => new Promise(resolve => setImmediate(resolve));

class ExcelError {
    constructor(code) { this.code = code; }
}

function boot(onReady) {
    const associations = new Map();
    const events = new Map();
    const workers = [];
    const timeouts = new Map();
    let timerId = 0;
    let mutations = 0;
    class HostWorker {
        constructor(url, options) {
            this.events = new Map();
            this.requests = [];
            this.starts = 0;
            this.terminated = false;
            workers.push(this);
            assert.equal(url.href, 'https://localhost:7141/js/pkFormulaWorker.mjs');
            assert.equal(options.type, 'module');
        }
        addEventListener(name, handler) { this.events.set(name, handler); }
        postMessage(message) {
            assert.equal(message.version, 1);
            if (message.kind === 'start') this.starts++;
            else {
                assert.equal(message.build, build);
                this.requests.push({ ...message, wire: JSON.parse(message.request) });
            }
        }
        emit(data) { this.events.get('message')({ data }); }
        ready() { this.emit({ version: 1, kind: 'ready', build }); }
        reply(index, response) {
            this.emit({ version: 1, kind: 'reply', build, id: this.requests[index].id,
                response: JSON.stringify({ version: 1, ...response }) });
        }
        terminate() { this.terminated = true; }
    }

    const workbookDocument = { setSelectedDataAsync() { mutations++; } };
    const officeContext = { host: 'Excel', document: workbookDocument,
        requirements: { isSetSupported: (set, version) => set === 'SharedRuntime' && version === '1.1' } };
    const realm = createContext({
        Office: { context: officeContext, HostType: { Excel: 'Excel' }, onReady },
        CustomFunctions: {
            associate(id, fn) { assert.equal(associations.has(id), false); associations.set(id, fn); },
            Error: ExcelError
        },
        Worker: HostWorker, URL, TextEncoder, crypto: { randomUUID },
        setTimeout(callback) { timeouts.set(++timerId, callback); return timerId; },
        clearTimeout(id) { timeouts.delete(id); },
        location: { href: 'https://localhost:7141/' },
        localStorage: { getItem: () => JSON.stringify({ schemaVersion: 1, worksheetInputCells: '40' }),
            setItem() { mutations++; } },
        addEventListener: (name, handler) => events.set(name, handler),
        Excel: { run() { mutations++; throw new Error('unexpected worksheet API'); } }
    });
    runInContext(registration, realm);
    return { workers, associations, officeContext, events, mutations: () => mutations, timeouts,
        reloadScript: () => runInContext(registration, realm),
        invoke: (id, args, invocation = { address: 'Sheet1!E2' }) => associations.get(id)(...args, invocation) };
}

// Requests execute in post order as they do on the formula worker. Reply delivery is independent.
function stateful(worker) {
    const bindings = new Map();
    const responses = [];
    let delivered = 0;
    function process() {
        while (responses.length < worker.requests.length) {
            const { wire } = worker.requests[responses.length];
            const scope = JSON.stringify([wire.workbook, wire.producer]);
            let response;
            if (wire.operation === 'PKNCA') {
                bindings.delete(scope);
                if (wire.rejected || !(wire.args[2] > 0)) {
                    response = { kind: 'error', code: wire.rejected ?? '#NUM!' };
                } else {
                    const binding = { token: handle(responses.length + 1), workbook: wire.workbook, dose: wire.args[2] };
                    bindings.set(scope, binding);
                    response = { kind: 'handle', value: binding.token };
                }
            } else {
                const binding = [...bindings.values()].find(record =>
                    record.token === wire.args[0] && record.workbook === wire.workbook);
                response = binding ? spill('bolus') : { kind: 'error', code: '#N/A' };
                if (binding) {
                    const row = response.value.find(row => row[0] === 'CL');
                    row[1] *= binding.dose / 160;
                }
            }
            responses.push(response);
        }
    }
    return {
        process,
        flush() {
            process();
            while (delivered < responses.length) {
                worker.reply(delivered, responses[delivered]);
                delivered++;
            }
        },
        liveDoses() { return [...bindings.values()].map(binding => binding.dose); }
    };
}

test('Office registers 22 invariant PK names and starts the cold worksheet worker', async () => {
    const host = boot();
    host.reloadScript();
    const en = JSON.parse(read('../wwwroot/pkFunctions.json'));
    const sk = JSON.parse(read('../wwwroot/pkFunctions-sk.json'));
    assert.equal(en.allowErrorForDataTypeAny, true);
    assert.equal(sk.allowErrorForDataTypeAny, true);
    assert.match(manifest, /<AllFormFactors>\s+<ExtensionPoint xsi:type="CustomFunctions">/);
    const runtime = manifest.match(/<Runtime resid="([^"]*)" lifetime="long"/)[1];
    assert.match(manifest, new RegExp('<Page>\\s+<SourceLocation resid="' + runtime.replace('.', '\\.') + '"'));
    assert.match(manifest, /<bt:String id="Formula.Namespace" DefaultValue="BESH"/);
    assert.match(manifest, /<bt:Set Name="CustomFunctionsRuntime" MinVersion="1.2"/);
    const paneRequirements = manifest.split('<VersionOverrides')[0];
    assert.match(paneRequirements, /<Set Name="ExcelApi" MinVersion="1.1"/);
    assert.doesNotMatch(paneRequirements, /SharedRuntime|CustomFunctionsRuntime/);
    assert.match(manifest, /<bt:Url id="Formula.Script.Url" DefaultValue="https:\/\/localhost:7141\/js\/formulaFunctions\.js"/);
    assert.match(manifest, /<bt:Override Locale="sk-SK" Value="https:\/\/localhost:7141\/formulaFunctions-sk\.json"/);
    assert.match(read('../wwwroot/index.html'), /<script src="js\/formulaFunctions\.js"><\/script>/);

    assert.deepEqual(en.functions.map(fn => 'BESH.' + fn.name), scientificNames.map(name => 'BESH.PK.' + name));
    assert.deepEqual(sk.functions.map(fn => fn.name), en.functions.map(fn => fn.name));
    assert.deepEqual([...host.associations.keys()], en.functions.map(fn => fn.id));
    const calls = en.functions.map((fn, index) => {
        assert.match(fn.id, /^[A-Z0-9]+$/);
        assert.equal(fn.options.cancelable, true);
        assert.notEqual(fn.description, sk.functions[index].description);
        const scalar = index < 20;
        const inputs = index === 21 ? [handle(1)] :
            [...profile, ...(index === 20 ? [160, 'BOLUS'] : fn.parameters[2].name === 'dose' ? [160] : [])];
        if (index !== 21) {
            assert.deepEqual(fn.parameters.slice(0, 2).map(p => [p.type, p.dimensionality]), [['any', 'matrix'], ['any', 'matrix']]);
            assert.equal(fn.parameters.find(p => p.name === (scalar ? 'term' : 'terminalMask')).dimensionality, 'matrix');
        }
        assert.equal(fn.result.dimensionality, index === 21 ? 'matrix' : 'scalar');
        return host.invoke(fn.id, inputs);
    });
    assert.equal(host.workers.length, 1);
    const worker = host.workers[0];
    assert.equal(worker.starts, 1);
    assert.equal(worker.requests.length, 0);
    worker.ready();
    assert.equal(worker.requests.length, 22);
    en.functions.forEach((fn, i) => {
        assert.equal(worker.requests[i].wire.operation, 'PK' + scientificNames[i].toUpperCase());
        assert.equal(worker.requests[i].wire.inputCells, '40');
        if (i === 21) worker.reply(i, spill('bolus'));
        else worker.reply(i, { kind: i < 20 ? 'number' : 'handle', value: i < 20 ? i : handle(1) });
    });
    const results = await Promise.all(calls);
    assert.deepEqual(results.slice(0, 20), Array.from({ length: 20 }, (_, i) => i));
    assert.equal(results[20], handle(1));
    assert.deepEqual(plain(results[21]), display(spill('bolus')));
    assert.equal(host.mutations(), 0);
});

test('Shared Office registration exposes and invokes both formula families exactly once', async () => {
    const resource = id => manifest.match(new RegExp('<bt:Url id="' + id + '" DefaultValue="([^"]*)"'))[1];
    const asset = url => read('../wwwroot' + new URL(url).pathname);
    const script = asset(resource('Formula.Script.Url'));
    const index = read('../wwwroot/index.html');
    assert.equal(manifest.match(/xsi:type="CustomFunctions"/g).length, 1);
    assert.equal(index.split(new URL(resource('Formula.Script.Url')).pathname.slice(1)).length, 2);
    const pcoa = JSON.parse(read('../wwwroot/pcoa-functions.json')).functions;
    const en = JSON.parse(asset(resource('Formula.Metadata.Url')));
    const sk = JSON.parse(asset(manifest.match(/<bt:Override Locale="sk-SK" Value="([^"]*formulaFunctions-sk\.json)"/)[1]));
    for (const [combined, pk] of [[en, 'pkFunctions.json'], [sk, 'pkFunctions-sk.json']]) {
        assert.equal(combined.allowErrorForDataTypeAny, true);
        assert.deepEqual(combined.functions, [...JSON.parse(read('../wwwroot/' + pk)).functions, ...pcoa]);
    }

    const associations = new Map(), workers = new Map(), timers = new Map();
    const recordedApi = {
        associate(id, fn) { assert.ok(!associations.has(id), id); associations.set(id, fn); },
        Error: ExcelError
    };
    let ready;
    const officeReady = new Promise(resolve => { ready = resolve; });
    class Worker {
        constructor(url) {
            assert.ok(!workers.has(url.pathname), url.pathname);
            workers.set(url.pathname, this);
            this.requests = [];
            this.listeners = new Map();
        }
        addEventListener(name, callback) { this.listeners.set(name, callback); }
        postMessage(message) { this.requests.push(message); }
        emit(data) { this.listeners.get('message')({ data }); }
    }
    const host = createContext({
        Office: { onReady(callback) { return callback ? officeReady.then(callback) : officeReady; } },
        // An older script's generic startup flag must not suppress either scoped registration.
        beshFormulaRegistration: true,
        Worker, URL, crypto: { randomUUID }, TextEncoder,
        location: { href: 'https://localhost:7141/' },
        setTimeout(callback) { const id = Symbol(); timers.set(id, callback); return id; },
        clearTimeout(id) { timers.delete(id); }
    });

    runInContext(script, host);
    runInContext(script, host);
    assert.equal(associations.size, 0);
    host.CustomFunctions = recordedApi;
    ready();
    await officeReady;
    runInContext(script, host);
    assert.equal(associations.size, 30);
    assert.deepEqual(new Set(associations.keys()), new Set(en.functions.map(fn => fn.id)));
    assert.equal(workers.size, 0);

    const pkResult = associations.get('PKCMAX')(...profile, {});
    const pcoaResult = associations.get('MULTI.PCOA')([[0, 1], [1, 0]], {});
    const pkWorker = workers.get('/js/pkFormulaWorker.mjs');
    const pcoaWorker = workers.get('/js/pcoaFormulaWorker.mjs');
    assert.equal(workers.size, 2);
    assert.equal(pkWorker.requests[0].kind, 'start');
    pkWorker.emit({ version: 1, kind: 'ready', build });
    const [pkRequest] = pkWorker.requests.slice(1);
    const [pcoaRequest] = pcoaWorker.requests;
    assert.equal(pkWorker.requests.length, 2);
    assert.equal(pcoaWorker.requests.length, 1);
    assert.equal(JSON.parse(pkRequest.request).operation, 'PKCMAX');
    assert.deepEqual(JSON.parse(pcoaRequest.packet), {
        version: 1, operation: 'scores-direct', args: [[[0, 1], [1, 0]]]
    });
    pkWorker.emit({ version: 1, kind: 'reply', build, id: pkRequest.id,
        response: JSON.stringify({ version: 1, kind: 'number', value: 16 }) });
    pcoaWorker.emit({ version: 1, generation: pcoaRequest.generation, kind: 'ready' });
    pcoaWorker.emit({ version: 1, generation: pcoaRequest.generation, id: pcoaRequest.id,
        reply: JSON.stringify({ version: 1, value: [['Object', 'Axis 1'], [1, 0.5], [2, -0.5]] }) });
    assert.equal(await pkResult, 16);
    assert.deepEqual(plain(await pcoaResult), [['Object', 'Axis 1'], [1, 0.5], [2, -0.5]]);
    assert.equal(timers.size, 0);
});

test('Office formula transport distinguishes omissions, blank cells, native errors and mixed spills', async () => {
    const host = boot();
    const call = host.invoke('PKAUCT', [
        [[0], [1], [2], [3]], [[0], [null], ['0'], [new ExcelError('#DIV/0!')]], null, 'LINEAR', [['AUTO']]
    ]);
    const worker = host.workers[0];
    worker.ready();
    assert.deepEqual(worker.requests[0].wire.args,
        [[[0], [1], [2], [3]], [[0], [{ kind: 'blank' }], ['0'], [{ kind: 'error', raw: '#DIV/0!', native: '#DIV/0!' }]],
            null, 'LINEAR', [['AUTO']]]);
    worker.reply(0, { kind: 'error', code: '#DIV/0!' });
    assert.equal((await call).code, '#DIV/0!');
    const params = host.invoke('PKPARAMS', [handle(1)]);
    const mixed = spill('ev');
    worker.reply(1, mixed);
    const result = await params;
    assert.deepEqual(plain(result), display(mixed));
    assert.equal(result.find(row => row[0] === 'lag-last-zero')[1], 0);
    assert.equal(result.find(row => row[0] === 'AUCi')[1], '');
    const fallback = host.invoke('PKCMAX', profile);
    worker.reply(2, { kind: 'error', code: '#REF!' });
    assert.equal((await fallback).code, '#VALUE!');
    const oversize = host.invoke('PKCMAX', [Array(524289), profile[1]]);
    assert.equal((await oversize).code, '#NUM!');
    assert.equal(worker.requests.length, 3);
    const badProducer = host.invoke('PKNCA', [Array(524289), profile[1], 160, 'BOLUS']);
    assert.equal(worker.requests[3].wire.rejected, '#NUM!');
    assert.equal(worker.requests[3].wire.producer, JSON.stringify(['Sheet1', 'E2']));
    worker.reply(3, { kind: 'error', code: '#NUM!' });
    assert.equal((await badProducer).code, '#NUM!');
    assert.equal(host.mutations(), 0);
});

test('Office rejects out-of-order producer replies and cancels the current binding', async () => {
    const host = boot();
    const oldCall = { address: "'Run A'!$E$2" };
    const old = host.invoke('PKNCA', [...profile, 160, 'BOLUS'], oldCall);
    const worker = host.workers[0];
    worker.ready();
    const currentCall = { address: "'Run A'!E2" };
    const current = host.invoke('PKNCA', [...profile, 170, 'BOLUS'], currentCall);
    const independent = host.invoke('PKNCA', [...profile, 160, 'BOLUS'], { address: "'Run A'!E3" });
    oldCall.onCanceled();
    assert.equal(worker.requests.length, 3);
    assert.equal((await old).code, '#N/A');
    worker.reply(2, { kind: 'handle', value: handle(3) });
    worker.reply(0, { kind: 'handle', value: handle(1) });
    worker.reply(1, { kind: 'handle', value: handle(2) });
    assert.equal(await current, handle(2));
    assert.equal(await independent, handle(3));

    const canceledCall = { address: "'Run A'!E2" };
    const canceled = host.invoke('PKNCA', [...profile, 180, 'BOLUS'], canceledCall);
    canceledCall.onCanceled();
    assert.equal((await canceled).code, '#N/A');
    assert.equal(worker.requests[4].wire.rejected, '#N/A');
    assert.equal(worker.requests[4].wire.producer, worker.requests[1].wire.producer);
    worker.reply(3, { kind: 'handle', value: handle(4) });
    worker.reply(4, { kind: 'error', code: '#N/A' });
    assert.equal(host.mutations(), 0);
});

test('Office scopes handle operations to the document runtime and recovers after worker failure', async () => {
    let ready;
    const host = boot(() => new Promise(resolve => { ready = resolve; }));
    const unavailable = host.invoke('PKNCA', [...profile, 160, 'BOLUS'], {});
    assert.equal((await unavailable).code, '#N/A');
    const originalDocument = host.officeContext.document;
    delete host.officeContext.document;
    const queued = host.invoke('PKNCA', [...profile, 160, 'BOLUS']);
    assert.equal(host.workers.length, 0);
    host.officeContext.document = originalDocument;
    ready({ host: 'Excel' });
    await new Promise(resolve => setImmediate(resolve));
    const first = host.workers[0];
    first.emit({ version: 1, kind: 'failed' });
    assert.equal((await queued).code, '#N/A');
    assert.equal(first.terminated, true);

    const retried = host.invoke('PKNCA', [...profile, 160, 'BOLUS']);
    const recovered = host.workers[1];
    recovered.ready();
    const epoch = recovered.requests[0].wire.workbook;
    recovered.reply(0, { kind: 'handle', value: handle(10) });
    assert.equal(await retried, handle(10));
    const otherBook = boot();
    const simultaneous = otherBook.invoke('PKNCA', [...profile, 160, 'BOLUS']);
    const otherWorker = otherBook.workers[0];
    otherWorker.ready();
    assert.notEqual(otherWorker.requests[0].wire.workbook, epoch);
    otherWorker.reply(0, { kind: 'handle', value: handle(11) });
    assert.equal(await simultaneous, handle(11));
    assert.equal(otherBook.mutations(), 0);
    host.events.get('pagehide')();
    assert.equal(recovered.terminated, true);

    const foreign = host.invoke('PKPARAMS', [handle(10)]);
    const reopened = host.workers[2];
    reopened.ready();
    assert.notEqual(reopened.requests[0].wire.workbook, epoch);
    reopened.reply(0, { kind: 'error', code: '#N/A' });
    assert.equal((await foreign).code, '#N/A');

    const malformed = host.invoke('PKPARAMS', [handle(10)]);
    reopened.reply(1, { kind: 'matrix', value: [['bad shape']] });
    assert.equal((await malformed).code, '#N/A');
    assert.equal(reopened.terminated, true);
    assert.equal(host.mutations(), 0);
});

for (const [label, completed, dose, oversized] of [
    ['newer pending result', false, 320, false],
    ['newer completed result', true, 320, false],
    ['newer invalid dose', true, 0, false],
    ['newer preflight rejection', true, 320, true]
]) {
    test('Office initialization keeps the ' + label, async () => {
        let resume;
        const host = boot(() => new Promise(resolve => { resume = resolve; }));
        const document = host.officeContext.document;
        delete host.officeContext.document;
        const originalInvocation = { address: "'Sheet1'!$E$2" };
        const original = host.invoke('PKNCA', [...profile, 160, 'BOLUS'], originalInvocation);
        assert.equal(host.workers.length, 0);
        host.officeContext.document = document;
        const latest = host.invoke('PKNCA', oversized
            ? [Array(524289), profile[1], dose, 'BOLUS'] : [...profile, dose, 'BOLUS']);
        const worker = host.workers[0];
        const executor = stateful(worker);
        worker.ready();
        executor.process();
        if (completed) executor.flush();
        resume({ host: 'Excel' });
        await eventTurn();
        executor.flush();
        const oldResult = await original;
        const newResult = await latest;
        const order = worker.requests.map(({ wire }) => wire.rejected ?? wire.args[2]);
        const query = host.invoke('PKPARAMS', [typeof newResult === 'string' ? newResult : handle(1)]);
        executor.flush();
        const finalResult = await query;
        const observed = {
            order, previous: oldResult.code,
            newest: newResult.code ?? 'handle',
            binding: executor.liveDoses(),
            query: finalResult.code ?? finalResult.find(row => row[0] === 'CL')[1]
        };
        console.log(label, JSON.stringify(observed));
        const valid = dose > 0 && !oversized;
        const doubled = spill('bolus').value.find(row => row[0] === 'CL')[1] * 2;
        assert.deepEqual(observed, {
            order: [oversized ? '#NUM!' : dose], previous: '#N/A',
            newest: valid ? 'handle' : '#NUM!',
            binding: valid ? [dose] : [],
            query: valid ? doubled : '#N/A'
        });
        assert.equal(host.workers.length, 1);
        assert.equal(host.mutations(), 0);
        assert.equal(host.timeouts.size, 0);
    });
}

test('Office retires an existing token after a rejected edit without touching another producer', async () => {
    const host = boot();
    const first = host.invoke('PKNCA', [...profile, 160, 'BOLUS']);
    const worker = host.workers[0];
    const executor = stateful(worker);
    worker.ready();
    const other = host.invoke('PKNCA', [...profile, 240, 'BOLUS'], { address: 'Sheet1!E3' });
    executor.flush();
    const [old, independent] = await Promise.all([first, other]);
    const bad = host.invoke('PKNCA', [Array(524289), profile[1], 320, 'BOLUS']);
    executor.flush();
    assert.equal((await bad).code, '#NUM!');
    const stale = host.invoke('PKPARAMS', [old]);
    const separate = host.invoke('PKPARAMS', [independent]);
    executor.flush();
    assert.equal((await stale).code, '#N/A');
    assert.ok(Array.isArray(await separate));
    assert.deepEqual(executor.liveDoses(), [240]);
    assert.equal(host.mutations(), 0);
    assert.equal(host.timeouts.size, 0);
});

test('Office cancels readiness waiters and releases reservations on teardown', async () => {
    let resume;
    const host = boot(() => new Promise(resolve => { resume = resolve; }));
    const document = host.officeContext.document;
    delete host.officeContext.document;
    const invocation = { address: 'Sheet1!E2' };
    const canceled = host.invoke('PKNCA', [...profile, 160, 'BOLUS'], invocation);
    invocation.onCanceled();
    const tornDown = host.invoke('PKNCA', [...profile, 320, 'BOLUS'], { address: 'Sheet1!E3' });
    let settledBeforeReadiness = false;
    Promise.resolve(tornDown).then(() => { settledBeforeReadiness = true; });
    host.events.get('pagehide')();
    await eventTurn();
    const settledAtTeardown = settledBeforeReadiness;
    host.officeContext.document = document;
    resume({ host: 'Excel' });
    await eventTurn();
    assert.equal((await canceled).code, '#N/A');
    assert.equal((await tornDown).code, '#N/A');
    assert.equal(host.workers.length, 0);
    assert.equal(host.timeouts.size, 0);
    assert.equal(settledAtTeardown, true);
    const newCall = host.invoke('PKNCA', [...profile, 320, 'BOLUS']);
    const worker = host.workers[0];
    worker.ready();
    worker.reply(0, { kind: 'handle', value: handle(32) });
    assert.equal(await newCall, handle(32));
    assert.equal(host.mutations(), 0);
});

test('Office delivers complete typed PARAMS spills for EV bolus and infusion', async () => {
    const host = boot();
    for (const [index, name] of ['ev', 'bolus', 'infusion'].entries()) {
        const promise = host.invoke('PKPARAMS', [handle(index + 1)]);
        const worker = host.workers[0];
        if (index === 0) worker.ready();
        const valid = spill(name);
        worker.reply(index, valid);
        const result = plain(await promise);
        assert.deepEqual(result, display(valid));
        assert.deepEqual(result[0], header);
        assert.equal(result.find(row => row[0] === (name === 'ev' ? 'lag-last-zero' : 'Tmax'))[1],
            name === 'infusion' ? valid.value.find(row => row[0] === 'Tmax')[1] : 0);
    }
    assert.equal(host.mutations(), 0);
    assert.equal(host.timeouts.size, 0);
});

test('Office rejects malformed complete PARAMS replies before delivery and recovers', async () => {
    const byName = (reply, name) => reply.value.find(row => row[0] === name);
    const mutations = [
        ['text in numeric field', 'ev', r => { byName(r, 'AUCt')[1] = '14.5'; }],
        ['available without number', 'ev', r => { byName(r, 'AUCt')[1] = null; }],
        ['unavailable with number', 'ev', r => { byName(r, 'AUCi')[1] = 15; }],
        ['unknown status', 'ev', r => { byName(r, 'AUCi')[3] = 'not-a-reason'; }],
        ['inapplicable status', 'ev', r => { byName(r, 'AUCi')[3] = 'route-not-applicable'; }],
        ['wrong EV Vss reason', 'ev', r => { byName(r, 'vss-observed')[3] = 'invalid-gap'; }],
        ['wrong normalized unit', 'ev', r => { byName(r, 'AUCt')[2] = 'mg.h/L'; }],
        ['wrong tail', 'ev', r => { byName(r, 'AUCi')[4] = 'fitted'; }],
        ['duplicate endpoint', 'ev', r => { byName(r, 'Tmax')[0] = 'Tlast'; }],
        ['missing required endpoint', 'ev', r => { r.value.splice(r.value.findIndex(row => row[0] === 'AUCt'), 1); }],
        ['unknown endpoint', 'ev', r => { byName(r, 'AUCt')[0] = 'other-area'; }],
        ['wrong EV apparent label', 'ev', r => { byName(r, 'CL/F')[0] = 'CL'; }],
        ['wrong IV label', 'bolus', r => { byName(r, 'CL')[0] = 'CL/F'; }],
        ['wrong variant', 'ev', r => { r.profile.route = 'BOLUS'; }],
        ['partial pair incomplete', 'ev', r => { r.value.splice(r.value.findIndex(row => row[0] === 'partial-aumc'), 1); }],
        ['cutoff pair incomplete', 'ev', r => { r.value.splice(r.value.findIndex(row => row[0] === 'cutoff-auc'), 1); }],
        ['wrong optional flag', 'ev', r => { r.profile.partial = false; }],
        ['wrong profile metadata type', 'ev', r => { r.profile.partial = 1; }],
        ['unknown spill schema', 'ev', r => { r.spillSchema = 2; }],
        ['malformed header', 'ev', r => { r.value[0][1] = 'Result'; }],
        ['header alone', 'ev', r => { r.value.splice(1); }],
        ['oversized matrix', 'ev', r => { r.value = [r.value[0], ...Array(20000).fill(r.value[1])]; }]
    ];
    const failures = [];
    for (const [reason, name, mutate] of mutations) {
        const host = boot();
        const promise = host.invoke('PKPARAMS', [handle(1)]);
        const first = host.workers[0];
        first.ready();
        const malformed = spill(name);
        mutate(malformed);
        first.reply(0, malformed);
        const invalid = await promise;
        if (invalid.code !== '#N/A' || !first.terminated) failures.push(reason);
        const recovery = host.invoke('PKPARAMS', [handle(2)]);
        const worker = host.workers.at(-1);
        if (worker !== first) worker.ready();
        const valid = spill(name);
        worker.reply(worker.requests.length - 1, valid);
        assert.deepEqual(plain(await recovery), display(valid), reason);
        assert.equal(host.mutations(), 0, reason);
        assert.equal(host.timeouts.size, 0, reason);
    }
    console.log(JSON.stringify({ malformed: mutations.length, incorrectlyDelivered: failures }));
    assert.deepEqual(failures, []);
});

test('Office formula worker binds the managed calculation entry and fences versions', async () => {
    const messages = [];
    const scope = {
        addEventListener(kind, handler) { assert.equal(kind, 'message'); this.handler = handler; },
        postMessage: reply => messages.push(reply)
    };
    let dispatched = 0;
    listenForPkFormulas(scope, async () => ({
        BuildIdentity: () => build,
        Dispatch: request => {
            dispatched++;
            assert.equal(request, 'typed managed input');
            return 'typed managed result';
        }
    }));
    await scope.handler({ data: { kind: 'start', version: 1 } });
    assert.deepEqual(messages[0], { version: 1, kind: 'ready', build });
    await scope.handler({ data: { kind: 'invoke', version: 1, build, id: 8, request: 'typed managed input' } });
    assert.deepEqual(messages[1], { version: 1, kind: 'reply', build, id: 8, response: 'typed managed result' });
    await scope.handler({ data: { kind: 'invoke', version: 2, build, id: 9, request: 'typed managed input' } });
    assert.deepEqual(messages[2], { version: 1, kind: 'failed' });
    assert.equal(dispatched, 1);
});
