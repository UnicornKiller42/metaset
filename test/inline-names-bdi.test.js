// Names and file names quoted inside a sentence. Two right-to-left names
// in one list swapped places, and a right-to-left name followed by a comma
// or a quote mark could take it to its other side. Each quoted name is now
// its own bdi; the rest of the sentence stays text, and a note's plain text
// is as before. app.js runs only in a browser, so its code is taken from the
// source and run here with stand-ins.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { hiddenNotes } from '../src/ui-formats.js';
import { showControls } from '../src/ui-model.js';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

function h(tag, attrs = {}, ...children) {
  const e = { tag, textContent: '', children: [] };
  if ('text' in attrs) e.textContent = showControls(attrs.text);
  for (const c of children.flat()) e.children.push(typeof c === 'string' ? showControls(c) : c);
  return e;
}

const HE = 'דוד כהן';
const AR = 'محمد علي';

test('each figure author and file in a note is a part of its own, and the text is as before', () => {
  const [note] = hiddenNotes([{ type: 'figure-info', count: 2, names: [HE, AR], files: ['דוח.pdf'] }], 'pdf');
  assert.match(note.text, new RegExp(`\\(by ${HE}, ${AR}, from דוח\\.pdf\\)`));
  assert.doesNotMatch(note.text, /[﷐﷑⁦-⁩]/);
  assert.deepEqual(note.parts.filter((p) => typeof p !== 'string'), [{ value: HE }, { value: AR }, { value: 'דוח.pdf' }]);
  assert.equal(note.parts.map((p) => p.value ?? p).join(''), note.text);
});

test('names in other notes and in the lists of people are parts too', () => {
  const notes = hiddenNotes([
    { type: 'comment-authors', names: [HE, AR] },
    { type: 'printer', printers: [HE] },
    { type: 'reserved-by', names: [AR] },
  ], 'docx');
  for (const n of notes) assert.ok(n.parts.some((p) => typeof p !== 'string'), n.type);
  assert.deepEqual(notes[0].parts.filter((p) => typeof p !== 'string').map((p) => p.value), [HE, AR]);
});

test('the page shows each quoted name in a bdi, with a hidden control still shown as its code', () => {
  const noteText = new Function('h', `${fn('function withBdi(')}\n${fn('function noteText(')}\nreturn noteText;`)(h);
  const [note] = hiddenNotes([{ type: 'figure-info', count: 1, names: [HE, 'x‮abc'] }], 'pdf');
  const p = noteText(note);
  const bdis = p.children.filter((c) => typeof c !== 'string');
  assert.deepEqual(bdis.map((b) => [b.tag, b.textContent]), [['bdi', HE], ['bdi', 'x[U+202E]abc']]);
  assert.ok(p.children.filter((c) => typeof c === 'string').every((s) => !/\[U\+20|[⁦-⁩]/.test(s)));
  // A note with no parts (one with no wording of its own) is shown as its text.
  assert.deepEqual(noteText({ text: 'Odd part.' }).children, ['Odd part.']);
});

test('the dropped-files message and the saved line put the file name in a bdi', async () => {
  const shown = [];
  const openDropped = new Function('openBlob', 'showMessage', 'h', `${fn('async function openDropped(')}\nreturn openDropped;`)(
    async () => true, (text) => shown.push(text), h,
  );
  await openDropped([{ name: 'דוח שנתי.docx' }, { name: 'b.pdf' }]);
  const [msg] = shown;
  assert.ok(Array.isArray(msg));
  assert.deepEqual(msg.filter((c) => typeof c !== 'string').map((b) => [b.tag, b.textContent]), [['bdi', 'דוח שנתי.docx']]);
  assert.match(msg[0], /opened “$/);
  assert.match(msg[2], /^” and not the other one\./);

  const result = fn('function showResult(');
  assert.match(result, /\$\('result-sub'\)\.replaceChildren\('Saved as “', h\('bdi', \{ text: state\.saved\.name \}\), `” to your downloads\. \$\{summary\}`\)/);
  assert.doesNotMatch(result, /“\$\{state\.saved\.name\}”/);
});

test('showMessage takes text or a list of text and elements', () => {
  const m = { textContent: '', kids: null, classList: { toggle() {} }, replaceChildren: (...c) => { m.kids = c; } };
  const show = new Function('$', 'model', `${fn('function showMessage(')}\nreturn showMessage;`)(() => m, { showControls });
  show('a‮b');
  assert.equal(m.textContent, 'a[U+202E]b');
  const bdi = { tag: 'bdi' };
  show(['opened “⁧', bdi, '”']);
  assert.deepEqual(m.kids, ['opened “[U+2067]', bdi, '”']);
});
