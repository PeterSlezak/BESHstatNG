import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { createGeeBackground } from '../wwwroot/js/geeBackground.mjs';
import { sealCorrespondencePage } from '../wwwroot/js/correspondencePageIntegrity.mjs';

const first = '1'.repeat(32), second = '2'.repeat(32), build = '1/build';

function fixture(deadline, longDeadline) {
    const workers = [];
    const runner = createGeeBackground(() => {
        const listeners = new Map();
        const worker = {
            listeners, stops: 0,
            addEventListener(type, cb) { listeners.set(type, cb); },
            removeEventListener(type, cb) { assert.equal(listeners.get(type), cb); listeners.delete(type); },
            postMessage(data) { this.request = data; },
            terminate() { this.stops++; },
            send(kind, fields = {}) { listeners.get('message')?.({ data: { id: this.request.id, version: 1, kind, ...fields } }); }
        };
        workers.push(worker);
        return worker;
    }, deadline, longDeadline);
    return { ...runner, workers };
}

function assertClosed(worker) {
    assert.equal(worker.stops, 1);
    assert.equal(worker.listeners.size, 0);
}

test('MANOVA reuses a completed worker for projections and discards a cancelled fit', async () => {
    const f = fixture(3000);
    async function prepare(id, kind) {
        const opening = f.beginGeeInput(id, build, 'manova');
        const worker = f.workers.at(-1);
        assert.equal(worker.request.id, id);
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        const acceptance = f.appendGeeInput(id, 0, 'e30=');
        worker.send('input-accepted', { sequence: 0 });
        assert.equal((await acceptance).code, 'gee.worker.ready');
        const pending = f.finishGeeInput(id, 1);
        worker.send(kind);
        return { worker, pending };
    }
    async function consume(run, id, fitted) {
        if (fitted) run.worker.send('fit-finished');
        run.worker.send('phase', { phase: 'encode-start' });
        run.worker.send('worksheet-result-ready', { total: 1 });
        assert.deepEqual(await run.pending, { code: 'gee.worker.ok', pageCount: 1, fitted,
            ...(!fitted && { projected: true }) });
        const page = f.takeWorksheetResultPage(id, 0);
        run.worker.send('result-page', { sequence: 0, total: 1, document: 'fresh', final: true });
        assert.equal((await page).document, 'fresh');
        assert.equal(run.worker.stops, 0);
    }
    const fit = await prepare(first, 'fit');
    await consume(fit, first, true);
    const projection = await prepare(second, 'projection');
    assert.equal(projection.worker, fit.worker);
    await consume(projection, second, false);
    const next = await prepare(first, 'fit');
    const obsolete = next.worker.listeners.get('message');
    f.cancel(first);
    assert.equal((await next.pending).code, 'gee.worker.cancelled');
    assertClosed(next.worker);
    const retried = await prepare(second, 'fit');
    assert.notEqual(retried.worker, next.worker);
    obsolete({ data: { id: first, version: 1, kind: 'result-page', sequence: 0, total: 1, final: true, document: 'stale' } });
    await consume(retried, second, true);
    f.releaseManova();
    assertClosed(retried.worker);
});

test("MANOVA keeps the extended calculation deadline and still cancels immediately", async t => {
    t.mock.timers.enable({ apis: ["setTimeout"] });
    const f = fixture(30, 180);
    const opening = f.beginGeeInput(first, build, "manova");
    const worker = f.workers[0];
    worker.send("ready", { build });
    assert.equal((await opening).code, "gee.worker.ready");
    const input = f.appendGeeInput(first, 0, "e30=");
    worker.send("input-accepted", { sequence: 0 });
    assert.equal((await input).code, "gee.worker.ready");
    const done = f.finishGeeInput(first, 1);
    worker.send("fit");
    t.mock.timers.tick(31);
    assert.equal(worker.stops, 0);
    f.cancel(first);
    assert.equal((await done).code, "gee.worker.cancelled");
    assertClosed(worker);
});

test('phase 09 worksheet workflows cancel a pending fit and discard obsolete worker pages', async () => {
    const f = fixture(30000);
    async function fit(id, workflow) {
        const opening = f.beginGeeInput(id, build, workflow);
        const worker = f.workers.at(-1);
        assert.equal(worker.request.workflow, workflow);
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        const sent = f.appendGeeInput(id, 0, 'e30=');
        worker.send('input-accepted', { sequence: 0 });
        assert.equal((await sent).code, 'gee.worker.ready');
        return { worker, pending: f.finishGeeInput(id, 1) };
    }

    const old = await fit(first, 'psm');
    const obsolete = old.worker.listeners.get('message');
    old.worker.send('fit');
    old.worker.send('fit-progress', { completed: 3 });
    f.cancel(first);
    assert.equal((await old.pending).code, 'gee.worker.cancelled');
    assertClosed(old.worker);

    const current = await fit(second, 'spc');
    obsolete({ data: { id: first, version: 1, kind: 'worksheet-result-ready', total: 1 } });
    current.worker.send('fit');
    current.worker.send('fit-finished');
    current.worker.send('phase', { phase: 'encode-start' });
    current.worker.send('worksheet-result-ready', { total: 1 });
    assert.deepEqual(await current.pending, { code: 'gee.worker.ok', pageCount: 1, fitted: true });
    const last = f.takeWorksheetResultPage(second, 0);
    current.worker.send('result-page', { sequence: 0, total: 1, document: 'fresh', final: true });
    assert.equal((await last).document, 'fresh');
    assertClosed(current.worker);
});

test('NCA worker cancels obsolete validation and returns only fresh paged output', async () => {
    const f = fixture(30000);
    async function start(id) {
        const opening = f.beginGeeInput(id, build, 'pk-nca');
        const worker = f.workers.at(-1);
        assert.equal(worker.request.workflow, 'pk-nca');
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        const sent = f.appendGeeInput(id, 0, 'e30=');
        worker.send('input-accepted', { sequence: 0 });
        assert.equal((await sent).code, 'gee.worker.ready');
        return { worker, pending: f.finishGeeInput(id, 1) };
    }

    const review = await start(first);
    const obsolete = review.worker.listeners.get('message');
    f.cancel(first);
    assert.equal((await review.pending).code, 'gee.worker.cancelled');
    assertClosed(review.worker);

    const analysis = await start(second);
    obsolete({ data: { id: first, version: 1, kind: 'worksheet-result-ready', total: 1 } });
    analysis.worker.send('phase', { phase: 'encode-start' });
    analysis.worker.send('worksheet-result-ready', { total: 1 });
    assert.deepEqual(await analysis.pending, { code: 'gee.worker.ok', pageCount: 1, fitted: false });
    const last = f.takeWorksheetResultPage(second, 0);
    analysis.worker.send('result-page', { sequence: 0, total: 1, document: 'fresh-nca-report', final: true });
    assert.equal((await last).document, 'fresh-nca-report');
    assertClosed(analysis.worker);
});

test('multivariate requested pages release a timed-out run and admit a clean retry', async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const f = fixture(30);
    async function prepare(id) {
        const opening = f.beginGeeInput(id, build, 'multivariate');
        const worker = f.workers.at(-1);
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        const fragment = f.appendGeeInput(id, 0, 'e30=');
        assert.equal((await f.beginGeeInput(second, build, 'multivariate')).code, 'gee.worker.busy');
        worker.send('input-accepted', { sequence: 0 });
        assert.equal((await fragment).code, 'gee.worker.ready');
        const fit = f.finishGeeInput(id, 1);
        worker.send('fit');
        worker.send('fit-finished');
        worker.send('phase', { phase: 'encode-start' });
        worker.send('worksheet-result-ready', { total: 2 });
        assert.deepEqual(await fit, { code: 'gee.worker.ok', pageCount: 2, fitted: true });
        assert.equal(worker.request.kind, 'gee-input-complete');
        return worker;
    }

    const stalled = await prepare(first);
    const obsolete = stalled.listeners.get('message');
    const firstPage = f.takeCorrespondenceResultPage(first, 0);
    const raw = 'competing-risk-fragment-v1/{}\ncells\0\r\n\u2028';
    stalled.send('result-page', { sequence: 0, total: 2, document: raw, final: false });
    assert.equal(await firstPage, raw);
    assert.equal(stalled.request.sequence, 0);
    const pending = f.takeCorrespondenceResultPage(first, 1);
    t.mock.timers.tick(30);
    assert.equal(await pending, '\0gee.worker.timeout');
    assertClosed(stalled);

    const fresh = await prepare(second);
    const recovered = [];
    for (let sequence = 0; sequence < 2; sequence++) {
        const page = f.takeWorksheetResultPage(second, sequence);
        obsolete({ data: { version: 1, id: first, kind: 'result-page', sequence: 1, total: 2, document: 'stale', final: true } });
        assert.equal(fresh.request.sequence, sequence);
        fresh.send('result-page', { sequence, total: 2, document: `fresh-${sequence}`, final: sequence === 1 });
        recovered.push((await page).document);
    }
    assert.deepEqual(recovered, ['fresh-0', 'fresh-1']);
    assertClosed(fresh);

    const cancelled = await prepare(first);
    const cancelledPage = f.takeWorksheetResultPage(first, 0);
    f.cancel(first);
    assert.equal((await cancelledPage).code, 'gee.worker.cancelled');
    assertClosed(cancelled);

    const forgedStatus = await prepare(first);
    const checkedPage = f.takeCorrespondenceResultPage(first, 0);
    forgedStatus.send('result-page', { sequence: 0, total: 2, document: '\0gee.worker.timeout', final: false });
    assert.equal(await checkedPage, '\0gee.worker.protocol');
    f.cancel(first);
    assertClosed(forgedStatus);

    const badDigest = await prepare(first);
    const unsealedHeader = 'competing-risk-fragment-v1/' + JSON.stringify({
        Profile: 'ca-retained-v1', Table: null, Digest: '0'.repeat(64)
    });
    const body = 'cells\0\r\n\u2028\ud800';
    const document = await sealCorrespondencePage(unsealedHeader + '\n' + body);
    const expectedDigest = createHash('sha256').update(body).digest('hex').toUpperCase();
    assert.equal(document, unsealedHeader.replace('0'.repeat(64), expectedDigest) + '\n' + body);
    const validPage = f.takeCorrespondenceResultPage(first, 0);
    badDigest.send('result-page', { sequence: 0, total: 2, document, final: false });
    assert.equal(await validPage, document);
    const corruptPage = f.takeCorrespondenceResultPage(first, 1);
    badDigest.send('result-page', { sequence: 1, total: 2, document: document + 'x', final: true });
    assert.equal(await corruptPage, '\0gee.worker.protocol');
    assertClosed(badDigest);
});

test('Kruskal-Wallis ignores a late worker result and fails closed on a duplicate page', async () => {
    const f = fixture(3000);
    async function fit(id) {
        const opening = f.beginGeeInput(id, build, 'kruskal-wallis');
        const worker = f.workers.at(-1);
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        const accepted = f.appendGeeInput(id, 0, 'e30=');
        worker.send('input-accepted', { sequence: 0 });
        assert.equal((await accepted).code, 'gee.worker.ready');
        const pending = f.finishGeeInput(id, 1);
        worker.send('fit');
        return { worker, pending };
    }
    const cancelled = await fit(first);
    const stale = cancelled.worker.listeners.get('message');
    f.cancel(first);
    assert.equal((await cancelled.pending).code, 'gee.worker.cancelled');
    assertClosed(cancelled.worker);
    const live = await fit(second);
    stale({ data: { version: 1, id: first, kind: 'worksheet-result-ready', total: 1 } });
    live.worker.send('fit-finished');
    live.worker.send('phase', { phase: 'encode-start' });
    live.worker.send('worksheet-result-ready', { total: 2 });
    assert.equal((await live.pending).code, 'gee.worker.ok');
    const page = f.takeWorksheetResultPage(second, 0);
    live.worker.send('result-page', { sequence: 0, total: 2, document: 'first', final: false });
    assert.equal((await page).document, 'first');
    const next = f.takeWorksheetResultPage(second, 1);
    live.worker.send('result-page', { sequence: 0, total: 2, document: 'first', final: false });
    assert.equal((await next).code, 'gee.worker.protocol');
    assertClosed(live.worker);
});

test('ordinary worksheet results are pulled in order and a stalled or cancelled pull retires the run', async () => {
    const f = fixture(35);
    async function prepare(id, workflow) {
        const opening = f.beginGeeInput(id, build, workflow);
        const worker = f.workers.at(-1);
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        const sent = f.appendGeeInput(id, 0, 'e30=');
        worker.send('input-accepted', { sequence: 0 });
        assert.equal((await sent).code, 'gee.worker.ready');
        const reply = f.finishGeeInput(id, 1);
        worker.send('fit');
        worker.send('fit-finished');
        worker.send('phase', { phase: 'encode-start' });
        worker.send('worksheet-result-ready', { total: 2 });
        assert.deepEqual(await reply, { code: 'gee.worker.ok', pageCount: 2, fitted: true });
        return worker;
    }

    const stalled = await prepare(first, 'cox');
    assert.equal(stalled.request.kind, 'gee-input-complete');
    assert.equal((await f.takeWorksheetResultPage(first, 0)).code, 'gee.worker.timeout');
    assert.equal((await f.takeWorksheetResultPage(first, 0)).code, 'gee.worker.timeout');
    assertClosed(stalled);

    const cancelled = await prepare(first, 'mmrm');
    const unfinished = f.takeWorksheetResultPage(first, 0);
    f.cancel(first);
    assert.equal((await unfinished).code, 'gee.worker.cancelled');
    assertClosed(cancelled);

    const misordered = await prepare(first, 'lmm');
    const rejected = f.takeWorksheetResultPage(first, 0);
    misordered.send('result-page', { sequence: 1, total: 2, final: true, document: '{}' });
    assert.equal((await rejected).code, 'gee.worker.protocol');
    assertClosed(misordered);

    const recovered = await prepare(second, 'cox');
    for (let sequence = 0; sequence < 2; sequence++) {
        const expected = f.takeWorksheetResultPage(second, sequence);
        assert.equal(recovered.request.kind, 'worksheet-result-next');
        assert.equal(recovered.request.sequence, sequence);
        const document = JSON.stringify({ sequence });
        recovered.send('result-page', { sequence, total: 2, final: sequence === 1, document });
        assert.deepEqual(await expected, { code: 'gee.worker.ok', document });
    }
    assertClosed(recovered);
});

test('GEE background cancel revokes bootstrap and disposes its listeners', async () => {
    const f = fixture();
    const response = f.start(first, build, '{}');
    f.cancel(first);
    assert.equal((await response).code, 'gee.worker.cancelled');
    assertClosed(f.workers[0]);
});

test('GEE background ignores obsolete callbacks and cancellation after reverse completion', async () => {
    const f = fixture();
    const old = f.start(first, build, '{}');
    const callOld = f.workers[0].listeners.get('message');
    f.workers[0].send('ready', { build });
    f.workers[0].send('fit');
    f.cancel(first);
    const next = f.start(second, build, '{}');
    f.cancel(first);
    f.workers[1].send('ready', { build });
    f.workers[1].send('fit');
    f.workers[1].send('result', { document: 'fresh' });
    callOld({ data: { id: first, version: 1, kind: 'result', document: 'stale' } });
    assert.equal((await old).code, 'gee.worker.cancelled');
    assert.deepEqual(await next, { code: 'gee.worker.ok', document: 'fresh', fitted: true });
    f.workers.forEach(assertClosed);
});

test('GEE background active deadline terminates the worker and retry starts fresh', async () => {
    const f = fixture(12);
    const expired = f.start(first, build, '{}');
    f.workers[0].send('ready', { build });
    f.workers[0].send('fit');
    assert.equal((await expired).code, 'gee.worker.timeout');
    const ok = f.start(second, build, '{}');
    f.workers[1].send('ready', { build });
    f.workers[1].send('result', { document: 'validation document' });
    assert.equal((await ok).fitted, false);
    f.workers.forEach(assertClosed);
});

test('GEE background maps startup and build mismatch without retrying', async () => {
    const fail = createGeeBackground(() => { throw new Error('module url'); });
    assert.equal((await fail.start(first, build, '{}')).code, 'gee.worker.startup');
    const f = fixture();
    const result = f.start(first, build, '{}');
    f.workers[0].send('error', { code: 'gee.worker.version' });
    assert.equal((await result).code, 'gee.worker.version');
    assertClosed(f.workers[0]);
});

test('GEE background rejects malformed messages and refuses overlapping work', async () => {
    const f = fixture();
    assert.equal((await f.start('bad-id', build, '{}')).code, 'gee.worker.protocol');
    assert.equal(f.workers.length, 0);
    const result = f.start(first, build, '{}');
    assert.equal((await f.start(second, build, '{}')).code, 'gee.worker.busy');
    f.workers[0].send('ready', { build });
    f.workers[0].send('fit');
    f.workers[0].send('fit');
    assert.equal((await result).code, 'gee.worker.protocol');
    assertClosed(f.workers[0]);
});

test('fragmented GEE input rejects a skipped fragment, cancels and then can fit once and consume ordered reply pages', async () => {
    const f = fixture();
    const begin = async id => {
        const opening = f.beginGeeInput(id, build);
        const worker = f.workers.at(-1);
        assert.equal(worker.request.kind, 'gee-input-start');
        worker.send('ready', { build });
        assert.equal((await opening).code, 'gee.worker.ready');
        return worker;
    };
    const bad = await begin(first);
    assert.equal((await f.appendGeeInput(first, 1, 'YQ==')).code, 'gee.worker.protocol');
    assertClosed(bad);
    const cancelled = await begin(first);
    const unfinished = f.appendGeeInput(first, 0, 'YQ==');
    f.cancel(first);
    assert.equal((await unfinished).code, 'gee.worker.cancelled');
    assertClosed(cancelled);
    const worker = await begin(second);
    for (let sequence = 0; sequence < 2; sequence++) {
        const part = f.appendGeeInput(second, sequence, 'YQ==');
        assert.equal(worker.request.sequence, sequence);
        worker.send('input-accepted', { sequence });
        assert.equal((await part).code, 'gee.worker.ready');
    }
    const result = f.finishGeeInput(second, 2);
    assert.equal(worker.request.kind, 'gee-input-complete');
    worker.send('fit');
    worker.send('fit-finished');
    worker.send('result-page', { sequence: 0, total: 2, final: false, document: 'cells' });
    worker.send('result-page', { sequence: 1, total: 2, final: true, document: 'receipt' });
    assert.equal((await result).fitted, true);
    assert.equal((await result).pageCount, 2);
    assert.equal(f.takeResultPage(first, 0), null);
    assert.equal(f.takeResultPage(second, 0), 'cells');
    assert.equal(f.takeResultPage(second, 1), 'receipt');
    assert.equal(f.takeResultPage(second, 1), null);
    assertClosed(worker);
});

test('competing-risk pages preserve order and complete only on the final page', async () => {
    const f = fixture();
    const pending = f.start(first, build, '{}', 'competing-risk');
    const worker = f.workers[0];
    worker.send('ready', { build });
    worker.send('fit');
    worker.send('fit-finished');
    worker.send('result-page', { sequence: 0, total: 2, final: false, document: 'table' });
    assert.equal((await f.start(second, build, '{}')).code, 'gee.worker.busy');
    worker.send('result-page', { sequence: 1, total: 2, final: true, document: 'receipt' });
    assert.deepEqual((await pending).pages, ['table', 'receipt']);
    f.releaseCompetingRisk();
    assertClosed(worker);
});

test('competing-risk progress advances only on authenticated phase and ordered pages and retires a stalled transfer', async () => {
    const f = fixture(25);
    const opening = f.beginGeeInput(first, build, 'competing-risk');
    const worker = f.workers[0];
    assert.equal(worker.request.workflow, 'competing-risk');
    worker.send('ready', { build });
    await opening;
    assert.equal(f.progress(first), 1);
    assert.equal(f.progress(second), 0);
    const page = f.appendGeeInput(first, 0, 'e30=');
    worker.send('input-accepted', { sequence: 0 });
    assert.equal((await page).code, 'gee.worker.ready');
    const result = f.finishGeeInput(first, 1);
    worker.send('phase', { phase: 'decode-start' });
    worker.send('phase', { phase: 'decode-end' });
    worker.send('fit');
    worker.send('fit-finished');
    worker.send('result-page', { sequence: 0, total: 2, final: false, document: 'cells' });
    assert.equal(f.progress(first), 7);
    assert.equal(f.takeResultPage(first, 0), null);
    assert.equal((await result).code, 'gee.worker.timeout');
    assert.equal(f.progress(first), 0);
    assertClosed(worker);
});

for (const [label, change] of [
    ['missing', { sequence: 2, final: true }],
    ['repeated', { sequence: 0 }],
    ['wrong total', { total: 2, final: true }],
    ['early final', { final: true }],
    ['wrong run', { id: second }]
]) test(`competing-risk worker rejects ${label} pages`, async () => {
    const f = fixture();
    const pending = f.start(first, build, '{}', 'competing-risk');
    const worker = f.workers[0];
    worker.send('ready', { build });
    worker.send('result-page', { sequence: 0, total: 3, final: false, document: 'first' });
    worker.send('result-page', { sequence: 1, total: 3, final: false, document: 'second', ...change });
    assert.equal((await pending).code, 'gee.worker.protocol');
    assertClosed(worker);
});

for (const [workflow, description] of [["multivariate", "multivariate"], ["basic-regression", "stepwise"]]) {
test(`${description} fit progress advances only on increasing work and a stalled fit still times out`, async t => {
    t.mock.timers.enable({ apis: ["setTimeout"] });
    const f = fixture(30);
    async function fit(id) {
        const opening = f.beginGeeInput(id, build, workflow);
        const worker = f.workers.at(-1);
        worker.send("ready", { build });
        assert.equal((await opening).code, "gee.worker.ready");
        const fragment = f.appendGeeInput(id, 0, "e30=");
        worker.send("input-accepted", { sequence: 0 });
        assert.equal((await fragment).code, "gee.worker.ready");
        const pending = f.finishGeeInput(id, 1);
        worker.send("fit");
        return { worker, pending };
    }
    const stalled = await fit(first);
    const progress = f.progress(first);
    t.mock.timers.tick(20);
    stalled.worker.send("fit-progress", { completed: 32 });
    assert.equal(f.progress(first), progress + 1);
    t.mock.timers.tick(20);
    assert.equal(stalled.worker.stops, 0);
    t.mock.timers.tick(10);
    assert.equal((await stalled.pending).code, "gee.worker.timeout");
    assertClosed(stalled.worker);

    const malformed = await fit(second);
    malformed.worker.send("fit-progress", { completed: 32 });
    malformed.worker.send("fit-progress", { completed: 32 });
    assert.equal((await malformed.pending).code, "gee.worker.protocol");
    assertClosed(malformed.worker);
});
}
