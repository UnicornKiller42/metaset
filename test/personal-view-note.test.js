// The note on a shared workbook's personal views says what they are: a view
// for each person who opened the workbook, named after them. It used the
// line for a list of people who commented or edited, which they need not be.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { hiddenNotes } from '../src/ui-formats.js';

const views = { type: 'people', parts: ['xl/workbook.xml'], names: ['Jane Doe'] };
const persons = { type: 'people', parts: ['xl/persons/person.xml'], names: ['Cora Commenter'] };
const texts = (warnings) => hiddenNotes(warnings, 'xlsx').filter((n) => n.type === 'people').map((n) => n.text);

test('personal views get their own line', () => {
  const [text] = texts([views]);
  assert.match(text, /^This shared workbook keeps a personal view for each person who opened it, named after them: Jane Doe\./);
  assert.doesNotMatch(text, /commented or edited/);
  assert.match(text, /metaset doesn't change those/);
});

test('a list of people in threaded comments keeps the usual line', () => {
  const t = texts([views, persons]);
  assert.equal(t.length, 2);
  assert.match(t[1], /^This file keeps a list of the people who commented or edited: Cora Commenter\./);
});
