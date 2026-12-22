// A note marks each name it quotes so the page can put it in a bdi. Text
// from the file that a note quotes outside those marks, such as a date
// that isn't a date or a part name, can hold the same characters a mark
// uses; it stays as text, and the note's text is as written.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { hiddenNotes } from '../src/ui-formats.js';

const LOOKS_LIKE_A_MARK = '﷐0﷑';

test('a date with mark-like text stays text, not a part', () => {
  const [note] = hiddenNotes([{ type: 'bad-date', field: 'created', value: `x${LOOKS_LIKE_A_MARK}` }], 'docx');
  assert.ok(note.text.includes(`(“x${LOOKS_LIKE_A_MARK}”)`));
  assert.doesNotMatch(note.text, /object Object/);
  assert.ok(note.parts.every((p) => typeof p === 'string'));
});

test('a part name with mark-like text stays text, not a part', () => {
  const [note] = hiddenNotes([{ type: 'unreadable-part', parts: [`a${LOOKS_LIKE_A_MARK}.xml`] }], 'docx');
  assert.ok(note.text.includes(`a${LOOKS_LIKE_A_MARK}.xml`));
  assert.ok(note.parts.every((p) => typeof p === 'string'));
});

test('quoted names are still parts of their own, and the text joins back', () => {
  const [note] = hiddenNotes([{ type: 'comment-authors', names: [`Ann${LOOKS_LIKE_A_MARK}`, 'Bob'] }], 'docx');
  assert.deepEqual(note.parts.filter((p) => typeof p !== 'string'), [{ value: `Ann${LOOKS_LIKE_A_MARK}` }, { value: 'Bob' }]);
  assert.equal(note.parts.map((p) => p.value ?? p).join(''), note.text);
  assert.match(note.text, /: Ann﷐0﷑, Bob\./);
});

test('under a new cache version', () => {
  const sw = readFileSync(new URL('../sw.js', import.meta.url), 'utf8');
  assert.ok(Number(sw.match(/const CACHE_VERSION = 'v(\d+)';/)[1]) >= 184);
});
