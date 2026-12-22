// A Launch action's Windows /P with arguments and an unquoted path among
// them, as in /P (/s C:\Users\jdoe\run.txt), was taken for one path:
// reported whole, and "Remove everything" cut it to run.txt, dropping /s.
// An unquoted path next to quoted arguments ("C:\Program Files\x.exe"
// C:\Users\jdoe\a.txt) was not reported at all. Unless the whole /P is one
// path, its unquoted part is now split on whitespace (a path with a space
// needs quotes on Windows): each word that is a local path is reported and
// shortened to its file name, and the other words stay.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages } from './helpers.js';

function launchPdf(win) {
  const ps = pages(['Launch']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      [10, `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /Win << ${win} >> >> >>`],
    ],
    trailer: '/Root 1 0 R',
  }]);
}
const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');
const removed = (pdf) => Buffer.from(writeMetadata(pdf, { removeAll: true })).toString('latin1');

test('an unquoted path after an argument: the path alone is reported and shortened', () => {
  const pdf = launchPdf('/F (notepad.exe) /P (/s C:\\\\Users\\\\jdoe\\\\run.txt)');
  assert.deepEqual(find(pdf).targets, ['C:\\Users\\jdoe\\run.txt']);
  const text = removed(pdf);
  assert.doesNotMatch(text, /jdoe|Users/);
  assert.match(text, /\/P \(\/s run\.txt\)/);
  assert.equal(find(writeMetadata(pdf, { removeAll: true })), undefined);
});

test('an unquoted path next to a quoted program is reported and shortened', () => {
  const pdf = launchPdf('/F (cmd.exe) /P (\\"C:\\\\Program Files\\\\x.exe\\" C:\\\\Users\\\\jdoe\\\\a.txt -q)');
  assert.deepEqual([...find(pdf).targets].sort(), ['C:\\Program Files\\x.exe', 'C:\\Users\\jdoe\\a.txt']);
  const text = removed(pdf);
  assert.doesNotMatch(text, /jdoe|Users|Program/);
  assert.match(text, /\/P \("x\.exe" a\.txt -q\)/);
  assert.equal(find(writeMetadata(pdf, { removeAll: true })), undefined);
});

test('several unquoted paths and arguments: each path is shortened, the rest stays', () => {
  const pdf = launchPdf('/F (diff.exe) /P (-u \\\\\\\\fs01\\\\team\\\\old.txt /Users/qmarlowe/new.txt  -q)');
  assert.deepEqual([...find(pdf).targets].sort(), ['/Users/qmarlowe/new.txt', '\\\\fs01\\team\\old.txt']);
  assert.match(removed(pdf), /\/P \(-u old\.txt new\.txt  -q\)/);
});

test('a /P that is one path with a space in it stays one path', () => {
  const pdf = launchPdf('/F (notepad.exe) /P (C:\\\\Users\\\\jdoe\\\\My Notes\\\\todo.txt)');
  assert.deepEqual(find(pdf).targets, ['C:\\Users\\jdoe\\My Notes\\todo.txt']);
  assert.match(removed(pdf), /\/P \(todo\.txt\)/);
});

test('unquoted arguments without a local path stay', () => {
  const pdf = launchPdf('/F (notepad.exe) /P (/s -n readme.txt notes\\\\a.txt)');
  assert.equal(find(pdf), undefined);
  assert.match(removed(pdf), /\/P \(\/s -n readme\.txt notes\\\\a\.txt\)/);
});
