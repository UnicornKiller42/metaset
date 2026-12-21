// A name typed into "Save the new copy as" still gets an ending the copy
// opens with. app.js runs only in a browser, so its save code is taken from
// its source and run here with stand-ins.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { saveName } from '../src/ui-formats.js';

const src = readFileSync(new URL('../src/app.js', import.meta.url), 'utf8');

function fn(head) {
  const start = src.indexOf(head);
  assert.ok(start >= 0, `${head} not found in app.js`);
  return src.slice(start, src.indexOf('\n}\n', start) + 2);
}

// Saves a file of `kind` opened as `opened` with `typed` in the name box,
// and returns the name the download was offered under.
function savedAs(kind, opened, typed) {
  const downloads = [];
  const els = { 'out-name': { value: typed } };
  const state = { name: opened, kind, doc: { flags: {}, write: () => new Uint8Array([1]) }, fields: [], initial: {}, form: {}, fixes: {}, presetId: '' };
  const model = { changesForSave: () => ({}) };
  const save = new Function('state', 'model', 'resolvePreset', 'saveName', 'download', 'showResult', 'showResultError', '$', `${fn('function save(')}\nreturn save;`)(
    state, model, () => null, saveName, (bytes, name) => downloads.push(name), () => {}, (text) => assert.fail(text), (id) => els[id],
  );
  save({ preventDefault() {} });
  assert.equal(downloads.length, 1);
  assert.equal(state.saved.name, downloads[0]);
  return downloads[0];
}

describe('the name typed for the new copy', () => {
  test('a name without an ending gets the one of the kind of file', () => {
    assert.equal(savedAs('pdf', 'cv.pdf', 'cv final'), 'cv final.pdf');
    assert.equal(savedAs('docx', 'letter.docx', 'letter-clean'), 'letter-clean.docx');
    assert.equal(savedAs('ods', 'budget.ods', 'budget 2026'), 'budget 2026.ods');
  });

  test('a document ending of another kind is swapped for the right one', () => {
    assert.equal(savedAs('pdf', 'cv.pdf', 'cv.docx'), 'cv.pdf');
    assert.equal(savedAs('xlsx', 'budget.xlsx', 'budget.pdf'), 'budget.xlsx');
  });

  test('a fitting ending, a template ending and an empty box are kept as before', () => {
    assert.equal(savedAs('pdf', 'cv.pdf', 'CV.PDF'), 'CV.PDF');
    assert.equal(savedAs('docx', 'memo.dotx', 'memo-clean.dotx'), 'memo-clean.dotx');
    assert.equal(savedAs('pdf', 'cv.pdf', '   '), 'cv.pdf');
    assert.equal(savedAs('pdf', 'scan', ''), 'scan.pdf');
  });
});
