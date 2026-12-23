// The hint under a name box and the form warnings quote a name inside an
// English sentence. A right-to-left name there could take the quote mark
// or full stop after it to its other side, so each quoted name is now a
// part of its own that the page shows in a bdi. The plain text is as
// before. app.js runs only in a browser, so its code is taken from the
// source and run here with stand-ins.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { fixHint, fixHintParts } from '../src/ui-formats.js';
import * as model from '../src/ui-model.js';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function h(tag, attrs = {}, ...children) {
  const e = { tag, textContent: '', children: [] };
  if ('text' in attrs) e.textContent = model.showControls(attrs.text);
  for (const c of children.flat()) e.children.push(typeof c === 'string' ? model.showControls(c) : c);
  return e;
}

const HE = 'דוד כהן';
const fix = { id: 'comment-authors', name: true, tail: 'Comments keep their text.' };

test('the hint puts the author in a part of its own, and its text is as before', () => {
  assert.equal(fixHint(fix, 'docx', ` ${HE} `), `Leave the name empty to use the author, “${HE}”. Comments keep their text.`);
  const parts = fixHintParts(fix, 'docx', HE);
  assert.deepEqual(parts.filter((p) => typeof p !== 'string'), [{ value: HE }]);
  assert.equal(parts.map((p) => p.value ?? p).join(''), fixHint(fix, 'docx', HE));
  for (const a of ['', null]) assert.ok(fixHintParts(fix, 'pdf', a).every((p) => typeof p === 'string'));
  assert.equal(fixHintParts({ hint: 'No name.' }, 'docx', HE).join(''), 'No name.');
  assert.equal(fixHintParts({}, 'docx', HE), undefined);
});

test('a form warning keeps each quoted field name apart, and its text is as before', () => {
  const fields = [
    { key: 'c', label: HE, type: 'date', role: 'created' },
    { key: 'm', label: 'محمد', type: 'date', role: 'modified' },
  ];
  const form = { c: { local: '2026-12-01T10:00:00', offset: 'Z' }, m: { local: '2026-11-01T10:00:00', offset: 'Z' } };
  const [w] = model.checkForm(fields, form, { now: new Date('2026-12-16T12:00:00Z') });
  assert.equal(w.text, `“محمد” is earlier than “${HE}”. No app writes it that way.`);
  assert.deepEqual(w.parts.filter((p) => typeof p !== 'string'), [{ value: 'محمد' }, { value: HE }]);
  assert.equal(w.parts.map((p) => p.value ?? p).join(''), w.text);
});

test('the page shows the quoted names of hints and warnings in a bdi', () => {
  const withBdi = new Function('h', `${fn('function withBdi(')}\nreturn withBdi;`)(h);
  const out = withBdi(fixHintParts(fix, 'docx', 'x‮abc'));
  assert.deepEqual(out.filter((c) => typeof c !== 'string').map((b) => [b.tag, b.textContent]), [['bdi', 'x[U+202E]abc']]);
  assert.match(fn('function renderFixHints('), /withBdi\(fixHintParts\(/);
  const warnings = fn('function renderWarnings(');
  assert.equal(warnings.match(/withBdi\(w\.parts \?\? \[w\.text\]\)/g)?.length, 2);
  assert.match(warnings, /const text = list\.map\(\(w\) => w\.text\)/);
});

test('under a new cache version', () => {
  const sw = readFileSync(new URL('../sw.js', import.meta.url), 'utf8');
  assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 185);
});
