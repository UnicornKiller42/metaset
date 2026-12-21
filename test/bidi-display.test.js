// Bidi override, embedding and isolate controls in a value read from a file
// would reorder what the page shows around them: a link target ending in
// "\u202Efdp.exe" would read as "exe.pdf" and turn the rest of its sentence
// around. The page shows them as their code point; the saved file keeps them.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { showControls } from '../src/ui-model.js';
import { hiddenNotes } from '../src/ui-formats.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const BIDI = /[\u202A-\u202E\u2066-\u2069]/;

test('showControls shows each bidi control as its code point and leaves other text alone', () => {
  assert.equal(showControls('report\u202Efdp.exe'), 'report[U+202E]fdp.exe');
  assert.equal(showControls('\u202A\u202B\u202C\u202D\u2066\u2067\u2068\u2069'),
    '[U+202A][U+202B][U+202C][U+202D][U+2066][U+2067][U+2068][U+2069]');
  for (const s of ['שלום עולם', 'مرحبا\u200F', 'Jane Doe', 'a\u200Bb', '<img src=x>']) assert.equal(showControls(s), s);
});

test('a local file link with a bidi override can no longer turn its note around', () => {
  const [note] = hiddenNotes([{ type: 'local-file-links', count: 1, pictures: 0, targets: ['C:\\Users\\bob\\invoice\u202Efdp.exe'] }]);
  assert.match(note.text, BIDI);
  const shown = showControls(note.text);
  assert.doesNotMatch(shown, BIDI);
  assert.match(shown, /invoice\[U\+202E\]fdp\.exe, which can show a user name/);
});

test('app.js puts text from h() and its string children through showControls', () => {
  const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');
  const start = src.indexOf('function h(');
  const code = src.slice(start, src.indexOf('\n}\n', start) + 2);
  const made = [];
  const document = {
    createElement: (tag) => {
      const el = { tag, kids: [], textContent: '', setAttribute() {}, addEventListener() {}, append(...c) { this.kids.push(...c); } };
      made.push(el);
      return el;
    },
  };
  const h = new Function('document', 'model', `${code}; return h;`)(document, { showControls });
  const el = h('p', { text: 'x\u202Ey' });
  assert.equal(el.textContent, 'x[U+202E]y');
  const dt = h('dt', {}, 'Made up \u2067name', { tag: 'code' });
  assert.equal(dt.kids[0], 'Made up [U+2067]name');
  assert.equal(dt.kids[1].tag, 'code');
  for (const sink of ["$('file-name').textContent = model.showControls(state.name)", 'model.showControls(model.verdictLine(']) {
    assert.ok(src.includes(sink), `${sink} in app.js`);
  }
});

test('the saved file keeps the bidi control as it was', () => {
  const docx = readFileSync(new URL('../examples/jane-doe-cover-letter.docx', import.meta.url));
  const v = 'Q3 \u202Etroper';
  const m = readOfficeMetadata(writeOfficeMetadata(docx, { core: { title: v }, custom: { ['\u202Ename']: v } }));
  assert.equal(m.core.title, v);
  assert.equal(m.custom['\u202Ename'], v);
});
