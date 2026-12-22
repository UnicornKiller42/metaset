// The note on a list of people said "metaset doesn't change those", but the
// name fixes do reach two lists: Word's word/people.xml takes the new name
// of each person whose comments or tracked changes get one (and loses their
// account IDs), and Excel's xl/persons takes the new comment name for
// everyone. The note now says so when that fix is offered. Other lists
// (personal views, an Excel revision history) still say metaset keeps them.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { hiddenNotes } from '../src/ui-formats.js';

const comments = (part) => ({ type: 'comment-authors', parts: [part], names: ['Cora Commenter'] });
const people = (parts, names = ['Cora Commenter', 'Nora Nobody']) => ({ type: 'people', parts, names });
const peopleNote = (notes) => notes.find((n) => n.type === 'people').text;

describe('the note on a list of people', () => {
  test('Word: the fixes rename the people they rename here too', () => {
    const text = peopleNote(hiddenNotes([comments('word/comments.xml'), people(['word/people.xml'])], 'docx'));
    assert.match(text, /^This file keeps a list of the people who commented or edited: Cora Commenter, Nora Nobody\./);
    assert.match(text, /If you change the name on the comments or tracked changes, this list takes the new name in place of theirs and loses their account IDs\./);
    assert.match(text, /metaset doesn't change anyone else on it/);
    assert.doesNotMatch(text, /doesn't change those/);
  });

  test('Word: tracked changes alone offer the fix too', () => {
    const tracked = { type: 'tracked-change-authors', parts: ['word/document.xml'], names: ['Tracy Tracker'] };
    assert.match(peopleNote(hiddenNotes([tracked, people(['word/people.xml'])], 'docx')), /this list takes the new name/);
  });

  test('Word: with no comment or tracked change to rename, nothing changes', () => {
    assert.match(peopleNote(hiddenNotes([people(['word/people.xml'])], 'docx')), /metaset doesn't change those/);
  });

  test('Excel: the comment fix renames everyone in xl/persons', () => {
    const text = peopleNote(hiddenNotes([comments('xl/comments1.xml'), people(['xl/persons/person.xml', 'xl/threadedComments/threadedComment1.xml'])], 'xlsx'));
    assert.match(text, /If you change the name on the comments, this list takes the new name in place of every name on it\./);
    assert.doesNotMatch(text, /doesn't change/);
  });

  test('Excel personal views are not renamed by any fix', () => {
    const text = peopleNote(hiddenNotes([comments('xl/comments1.xml'), people(['xl/workbook.xml'], ['Jane Doe'])], 'xlsx'));
    assert.match(text, /metaset doesn't change those/);
  });
});
