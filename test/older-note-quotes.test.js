// The note on an earlier version marks each old value as still in the file.
// It used to find the values by splitting the finished note on curly quotes,
// so a value holding ” ended its mark early and showed the rest as plain
// text. The marks now come from the list of values itself. app.js runs only
// in a browser, so the code is taken from its source and run here with
// stand-ins.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { olderNote, olderNoteParts } from '../src/ui-formats.js';
import { showControls } from '../src/ui-model.js';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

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

const marked = (p) => p.children.filter((c) => typeof c !== 'string' && c.attrs.class === 'old').map((c) => [c.attrs.class, c.textContent]);
const shown = (p) => p.children.filter((c) => typeof c === 'string' || c.attrs.class !== 'visually-hidden').map((c) => (typeof c === 'string' ? c : c.textContent)).join('');

describe('the note on an earlier version', () => {
  test('marks each old value whole, quotes and empty values included', () => {
    const older = [
      { key: 'Author', value: 'Jo ”the boss” Doe' },
      { key: 'Title', value: '“Draft” 3' },
      { key: 'Creator', value: 'say “hi”' },
      { key: 'Subject', value: '' },
    ];
    const p = noteWithOldValues(older);
    assert.deepEqual(marked(p), [['old', 'Jo ”the boss” Doe'], ['old', '“Draft” 3'], ['old', 'say “hi”']]);
    assert.match(shown(p), /: Author Jo ”the boss” Doe, Title “Draft” 3, Made with say “hi” and 1 more\. /);
  });

  test('marks an empty value as an empty mark', () => {
    const p = noteWithOldValues([{ key: 'Author', value: '' }, { key: 'Title', value: 'T' }]);
    assert.deepEqual(marked(p), [['old', ''], ['old', 'T']]);
  });

  test('shows a normal note as before, without the quotes', () => {
    const older = [{ key: 'Author', value: 'A' }, { key: 'Producer', value: 'B' }, { key: 'ModDate', value: '2020-01-02T00:00:00Z' }];
    const p = noteWithOldValues(older);
    assert.deepEqual(marked(p), [['old', 'A'], ['old', 'B']]);
    assert.equal(shown(p), olderNote(older).replace(/[“”]/g, ''));
  });

  test('the parts spell out the note word for word', () => {
    const older = [{ key: 'Author', value: 'x ” y' }, { key: 'Title', value: '' }, { key: 'CreationDate', value: 'd' }];
    const text = olderNoteParts(older).map((x) => (typeof x === 'string' ? x : x.old)).join('');
    assert.equal(text, olderNote(older));
    assert.match(text, /Author “x ” y”, Title “” and an older date\./);
    assert.equal(olderNoteParts([]), null);
  });

  test('renderFlags builds the note from the values, not from its text', () => {
    assert.match(fn('function renderFlags('), /noteWithOldValues\(state\.doc\.older\)/);
  });
});
