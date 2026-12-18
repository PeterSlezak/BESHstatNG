import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createGeeBackground } from '../wwwroot/js/geeBackground.mjs';

const first = '1'.repeat(32), second = '2'.repeat(32), build = '1/build';

function fixture(deadline) {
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
    }, deadline);
    return { ...runner, workers };
}

function assertClosed(worker) {
    assert.equal(worker.stops, 1);
    assert.equal(worker.listeners.size, 0);
}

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
