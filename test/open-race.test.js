// Opening a file while an earlier one is still being read: the earlier one
// must not replace the newer one when it finishes last. app.js runs only in
// a browser, so the opening code is taken from its source and run here with
// stand-ins whose timing the test controls.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function deferred() {
  let resolve, reject;
  const promise = new Promise((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}

const tick = () => new Promise((r) => setImmediate(r));

class OfficeComingSoon extends Error {}

// A file whose bytes arrive when the test says so.
function slowFile(name) {
  const d = deferred();
  return { name, arrayBuffer: () => d.promise, give: () => d.resolve(new TextEncoder().encode(name).buffer), fail: () => d.reject(new Error('gone')) };
}

function load({ openFile = async (name) => ({ kind: 'pdf', name, values: {}, flags: {}, facts: {} }), fetch } = {}) {
  const opening = src.match(/^let opening = 0;$/m);
  assert.ok(opening, 'app.js keeps an opening counter');
  const body = `let state = null;\n${opening[0]}\n${fn('async function openBlob(')}\n${fn('function reset(')}\n${fn('async function openSample(')}\n`
    + 'return { openBlob, reset, openSample, get state() { return state; } };';
  const messages = [];
  const renders = [];
  const el = { focus() {} };
  const model = { fieldList: () => [], formFromValues: () => ({}) };
  const SAMPLES = { pdf: { url: 'examples/jane-doe-cv.pdf', name: 'jane-doe-cv.pdf', type: 'application/pdf' } };
  class File { constructor(parts, name) { this.name = name; this.parts = parts; } async arrayBuffer() { return new TextEncoder().encode(this.name).buffer; } }
  const app = new Function('showMessage', 'openFile', 'openErrorText', 'OfficeComingSoon', 'model', 'render', 'SAMPLES', 'fetch', 'File', '$', body)(
    (text) => messages.push(text), openFile, (err) => `error: ${err.message}`, OfficeComingSoon, model,
    () => renders.push(app.state.name), SAMPLES, fetch, File, () => el,
  );
  return { app, messages, renders };
}

describe('opening one file while another is still loading', () => {
  test('a big file read last does not replace the small file opened after it', async () => {
    const { app, renders } = load();
    const big = slowFile('big.pdf');
    const small = slowFile('small.pdf');
    const a = app.openBlob(big);
    const b = app.openBlob(small);
    small.give();
    assert.equal(await b, true);
    big.give();
    assert.equal(await a, false);
    assert.equal(app.state.name, 'small.pdf');
    assert.deepEqual(renders, ['small.pdf']);
  });

  test('a file still being analysed is dropped when a newer one was opened', async () => {
    const slow = deferred();
    const { app, renders } = load({ openFile: (name) => (name === 'big.pdf' ? slow.promise : Promise.resolve({ kind: 'pdf', values: {}, flags: {}, facts: {} })) });
    const a = app.openBlob({ name: 'big.pdf', arrayBuffer: async () => new ArrayBuffer(4) });
    await tick(); // big.pdf is read and now in openFile
    const b = app.openBlob({ name: 'small.pdf', arrayBuffer: async () => new ArrayBuffer(4) });
    assert.equal(await b, true);
    slow.resolve({ kind: 'pdf', values: {}, flags: {}, facts: {} });
    assert.equal(await a, false);
    assert.equal(app.state.name, 'small.pdf');
    assert.deepEqual(renders, ['small.pdf']);
  });

  test('an older file that fails late does not show its error over the newer one', async () => {
    const { app, messages } = load();
    const big = slowFile('big.pdf');
    const small = slowFile('small.pdf');
    const a = app.openBlob(big);
    const b = app.openBlob(small);
    small.give();
    await b;
    big.fail();
    await a;
    assert.equal(app.state.name, 'small.pdf');
    assert.deepEqual(messages.filter(Boolean), []);
  });

  test('a file still loading when the page goes back to the start is dropped', async () => {
    const { app, renders } = load();
    const big = slowFile('big.pdf');
    const a = app.openBlob(big);
    app.reset();
    big.give();
    assert.equal(await a, false);
    assert.equal(app.state, null);
    assert.deepEqual(renders, []);
  });

  test('a slow sample does not replace a file dropped while it loads', async () => {
    const res = deferred();
    const { app, renders } = load({ fetch: () => res.promise });
    const s = app.openSample('pdf');
    const mine = slowFile('mine.pdf');
    const b = app.openBlob(mine);
    mine.give();
    assert.equal(await b, true);
    res.resolve({ ok: true, blob: async () => 'pdf bytes' });
    assert.equal(await s, false);
    assert.equal(app.state.name, 'mine.pdf');
    assert.deepEqual(renders, ['mine.pdf']);
  });

  test('a file on its own still opens', async () => {
    const { app, renders } = load({ fetch: async () => ({ ok: true, blob: async () => 'pdf bytes' }) });
    assert.equal(await app.openSample('pdf'), true);
    assert.equal(app.state.name, 'jane-doe-cv.pdf');
    assert.deepEqual(renders, ['jane-doe-cv.pdf']);
  });
});

test('the preset in the address applies only to the sample it opened', () => {
  assert.match(fn('async function openFromAddress('), /const opened = await openSample\(.*\);[\s\S]*if \(!opened \|\|/);
});
