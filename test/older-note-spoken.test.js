// The note on an earlier version shows each old value as a mark, without the
// quote marks the plain note puts around it. A screen reader reads the text,
// not the mark, so it heard the values run into the words around them. Each
// value now has quote marks that only a screen reader gets, and the page
// looks as before. app.js runs only in a browser, so the code is taken from
// its source and run here with stand-ins.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { olderNote, olderNoteParts } from '../src/ui-formats.js';
import { showControls } from '../src/ui-model.js';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
const css = readFileSync(new URL('../style.css', import.meta.url), 'utf8');
const sw = readFileSync(new URL('../sw.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function h(tag, attrs = {}) {
  const e = { tag, attrs: {}, textContent: '', children: [], append: (...c) => { e.children.push(...c); } };
  for (const [k, v] of Object.entries(attrs)) if (k === 'text') e.textContent = showControls(v); else e.attrs[k] = v;
  return e;
}

const noteWithOldValues = new Function('h', 'model', 'olderNoteParts', `${fn('function noteWithOldValues(')}\nreturn noteWithOldValues;`)(h, { showControls }, olderNoteParts);

const hiddenNode = (c) => typeof c !== 'string' && /\bvisually-hidden\b/.test(c.attrs.class ?? '');
const text = (c) => (typeof c === 'string' ? c : c.textContent);
const spoken = (p) => p.children.map(text).join('');
const shown = (p) => p.children.filter((c) => !hiddenNode(c)).map(text).join('');

describe('the note on an earlier version, read aloud', () => {
  const older = [
    { key: 'Author', value: 'Smith, J' },
    { key: 'Title', value: 'Draft 3' },
    { key: 'Subject', value: '' },
    { key: 'ModDate', value: '2020-01-02T00:00:00Z' },
  ];

  test('quotes each old value, as the plain note does', () => {
    assert.equal(spoken(noteWithOldValues(older)), olderNote(older));
    assert.match(spoken(noteWithOldValues(older)), /Author “Smith, J”, Title “Draft 3”, Subject “” and an older date\./);
  });

  test('keeps a value holding quote marks whole between its own quotes', () => {
    const o = [{ key: 'Author', value: 'Jo ”the boss” Doe' }];
    assert.equal(spoken(noteWithOldValues(o)), olderNote(o));
  });

  test('looks as before: the quotes are hidden, the marks unchanged', () => {
    const p = noteWithOldValues(older);
    assert.equal(shown(p), olderNote(older).replace(/[“”]/g, ''));
    const quotes = p.children.filter(hiddenNode);
    assert.equal(quotes.length, 6);
    assert.ok(quotes.every((q) => q.textContent === '“' || q.textContent === '”'));
    assert.deepEqual(p.children.filter((c) => typeof c !== 'string' && c.attrs.class === 'old').map((c) => c.textContent), ['Smith, J', 'Draft 3', '']);
  });

  test('the hidden class exists in the style sheet', () => {
    assert.match(css, /\.visually-hidden \{[^}]*clip-path: inset\(50%\)/);
  });

  test('under a new cache version', () => {
    assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 180);
  });
});
