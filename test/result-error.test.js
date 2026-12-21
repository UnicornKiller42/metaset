// When a save fails, or the copy can't be read back, the result section
// shows one error line. The section takes the focus, so its name is what a
// screen reader says first: that must be the error, not the hidden heading
// "This is what someone who opens the file will see". A copy that was saved
// keeps "Download it again", in case the browser didn't take the download.
// app.js runs only in a browser, so the code is taken from its source and
// run here with stand-ins.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function el(id) {
  const attrs = {};
  const e = {
    id, hidden: false, className: '', textContent: '', children: [],
    setAttribute: (k, v) => { attrs[k] = String(v); if (k === 'id') e.id = String(v); },
    getAttribute: (k) => attrs[k] ?? null,
    replaceChildren: (...c) => { e.children = c; },
    focus: () => {},
  };
  return e;
}

function load() {
  const els = {};
  const $ = (id) => (els[id] ??= el(id));
  $('result').hidden = true;
  $('result').setAttribute('aria-labelledby', 'result-title');
  const h = (tag, attrs = {}) => {
    const e = el(attrs.id ?? null);
    for (const [k, v] of Object.entries(attrs)) if (k === 'text') e.textContent = v; else e.setAttribute(k, v);
    if (attrs.id) els[attrs.id] = e;
    return e;
  };
  const showResultError = new Function('$', 'h', 'showSection', `${fn('function showResultError(')}\nreturn showResultError;`)($, h, () => {});
  return { $, showResultError };
}

const name = ($) => {
  const ids = $('result').getAttribute('aria-labelledby')?.split(/\s+/) ?? [];
  return ids.map((id) => $(id).textContent).join(' ');
};

describe('the result section after a failed save', () => {
  test('is named by the error line, not the hidden heading', () => {
    const { $, showResultError } = load();
    $('result-title').textContent = 'This is what someone who opens the file will see';
    showResultError("metaset couldn't write the new copy.");
    assert.equal($('result-title').hidden, true);
    assert.equal(name($), "metaset couldn't write the new copy.");
  });

  test('a copy that was not written has nothing to download again', () => {
    const { $, showResultError } = load();
    showResultError("metaset couldn't write the new copy.");
    assert.equal($('download-again').hidden, true);
  });

  test('a copy that was saved but not read back can be downloaded again', () => {
    const { $, showResultError } = load();
    showResultError("The new copy was saved, but metaset couldn't read it back.", { saved: true });
    assert.equal($('download-again').hidden, false);
  });

  test('a good save names the section by its heading again', () => {
    assert.match(fn('function showResult('), /setAttribute\('aria-labelledby', 'result-title'\)/);
  });

  test('a copy that was not read back is passed on as saved', () => {
    assert.match(fn('function showResult('), /showResultError\(rereadErrorText\(\), \{ saved: true \}\)/);
  });
});
