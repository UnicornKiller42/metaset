// The note that a new version is ready. It is a live region, and screen
// readers read a live region out when its text changes, not when a hidden
// one with its text already in it is shown. So the region is always on the
// page, empty, and the note is written into it when a new version takes over.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
const html = readFileSync(new URL('../index.html', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

// A tiny element: children, text and click handlers are all the test needs.
function el(tag = 'p') {
  return {
    tag, hidden: false, children: [], attrs: {}, handlers: {},
    replaceChildren(...kids) { this.children = kids; },
    addEventListener(type, f) { this.handlers[type] = f; },
    get textContent() { return this.children.map((c) => (typeof c === 'string' ? c : c.textContent)).join(''); },
  };
}

function load({ hasFile, hadController = true }) {
  const note = el();
  const listeners = {};
  let reloads = 0;
  const navigator = { serviceWorker: { controller: hadController ? {} : null, addEventListener: (t, f) => { listeners[t] = f; } } };
  const location = { reload: () => { reloads++; } };
  const h = (tag, attrs = {}) => {
    const e = el(tag);
    e.text = attrs.text ?? '';
    Object.defineProperty(e, 'textContent', { get: () => e.text });
    if (attrs.onclick) e.handlers.click = attrs.onclick;
    return e;
  };
  const ids = { 'update-note': note };
  const $ = (id) => ids[id] ?? el();
  const watch = new Function('navigator', 'location', '$', 'h', 'state', `${fn('function watchForUpdates(')}\nreturn watchForUpdates;`)(
    navigator, location, $, h, hasFile ? { name: 'cv.pdf' } : null,
  );
  watch();
  return { note, fire: () => listeners.controllerchange?.(), reloads: () => reloads };
}

describe('the new-version note', () => {
  test('the live region is on the page from the start, empty and not hidden', () => {
    const m = /<p [^>]*id="update-note"[^>]*>([\s\S]*?)<\/p>/.exec(html);
    assert.ok(m, 'index.html has the update note');
    assert.match(m[0], /role="status"/);
    assert.doesNotMatch(m[0], /\shidden[\s>]/);
    assert.equal(m[1].trim(), '');
  });

  test('with a file open, the note is written into the region when a new version takes over', () => {
    const { note, fire, reloads } = load({ hasFile: true });
    assert.equal(note.textContent, '');
    fire();
    assert.match(note.textContent, /A new version of metaset is ready\. Reload when you are done with this file\./);
    assert.equal(reloads(), 0);
    const button = note.children.find((c) => typeof c !== 'string');
    button.handlers.click();
    assert.equal(reloads(), 1);
  });

  test('a second change does not write the note twice', () => {
    const { note, fire } = load({ hasFile: true });
    fire();
    const first = note.children;
    fire();
    assert.equal(note.children, first);
  });

  test('with no file open the page reloads instead', () => {
    const { note, fire, reloads } = load({ hasFile: false });
    fire();
    assert.equal(reloads(), 1);
    assert.equal(note.textContent, '');
  });

  test('the first install on a first visit changes nothing', () => {
    const { note, fire, reloads } = load({ hasFile: true, hadController: false });
    fire();
    assert.equal(reloads(), 0);
    assert.equal(note.textContent, '');
  });
});
