// The line that says a file couldn't be opened is the page's only word on
// it: the focus stays where it was. It is an alert, and screen readers read
// a live region out when its text changes, not when a hidden one with its
// text already in it is shown. So the region is always on the page, empty,
// and showMessage only writes into it; an empty one takes no room.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');
const css = readFileSync(new URL('../style.css', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function load() {
  const classes = new Set();
  const m = { hidden: false, textContent: '', classList: { toggle: (c, on) => (on ? classes.add(c) : classes.delete(c)) } };
  const show = new Function('$', 'model', `${fn('function showMessage(')}\nreturn showMessage;`)(() => m, { showControls: (s) => s });
  return { m, classes, show };
}

describe('the message line', () => {
  test('is an alert on the page from the start, not hidden', () => {
    const tag = html.match(/<p\b[^>]*\bid="message"[^>]*>/)?.[0];
    assert.ok(tag, '#message not found in index.html');
    assert.match(tag, /role="alert"/);
    assert.doesNotMatch(tag, /\shidden\b/);
  });

  test('showMessage writes the text and never hides the region', () => {
    const { m, classes, show } = load();
    show("metaset couldn't read that file.");
    assert.equal(m.textContent, "metaset couldn't read that file.");
    assert.equal(m.hidden, false);
    show('');
    assert.equal(m.textContent, '');
    assert.equal(m.hidden, false);
    show('One file at a time.', true);
    assert.ok(classes.has('soft'));
    assert.equal(m.hidden, false);
  });

  test('an empty message takes no room', () => {
    const rule = css.match(/\.message:empty\s*\{([^}]*)\}/)?.[1];
    assert.ok(rule, '.message:empty rule not found in style.css');
    for (const p of ['margin', 'padding', 'border']) assert.match(rule, new RegExp(`(^|[;\\s])${p}:\\s*0\\b`), p);
    assert.doesNotMatch(rule, /display:\s*none/);
  });

  // The sample is the one way in that doesn't go through openBlob first. If
  // it doesn't empty the line before fetching, a second failed try writes
  // the same words over themselves: nothing changes, so nothing is read out,
  // and an older file's error sits there while the sample loads.
  test('trying the sample again empties the line first, so a repeat is read out', async () => {
    const said = [];
    const body = `let opening = 0;\n${fn('async function openSample(')}\nreturn openSample;`;
    const openSample = new Function('showMessage', 'SAMPLES', 'fetch', 'File', 'openBlob', body)(
      (text) => said.push(text), { pdf: { url: 'x.pdf', name: 'x.pdf', type: 'application/pdf' } },
      async () => { throw new Error('offline'); }, class {}, async () => true,
    );
    assert.equal(await openSample('pdf'), false);
    assert.equal(await openSample('pdf'), false);
    assert.equal(said.length, 4);
    assert.deepEqual([said[0], said[2]], ['', '']);
    assert.ok(said[1] && said[1] === said[3]);
  });
});
