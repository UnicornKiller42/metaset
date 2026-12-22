// A Launch action's Windows parameters are a command line: a path with a
// space in it is passed in double quotes, as in
// /P ("D:\Clients\Smith & Co\minutes.txt"). readMetadata missed such a
// path unless it held a folder named Users, and "Remove everything" left it
// whole, or cut it to minutes.txt" with the closing quote alone. Now the
// quotes are looked through: the path is reported, /P keeps the file name
// in its quotes, and a quoted /D folder is left out like an unquoted one.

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
const WIN = '/F (notepad.exe) /D (\\"D:\\\\Clients\\\\Smith\\") /P (\\"D:\\\\Clients\\\\Smith\\\\Q3 minutes.txt\\") /O (open)';
const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');

test('a quoted folder and file in /Win are reported', () => {
  const w = find(launchPdf(WIN));
  assert.ok(w, 'a local-file-links warning');
  assert.deepEqual(w.targets, ['D:\\Clients\\Smith', 'D:\\Clients\\Smith\\Q3 minutes.txt']);
});

test('"Remove everything" keeps the quotes around the file name and leaves the quoted folder out', () => {
  const out = writeMetadata(launchPdf(WIN), { removeAll: true });
  const text = Buffer.from(out).toString('latin1');
  assert.doesNotMatch(text, /Smith|Clients/);
  assert.match(text, /\/P \("Q3 minutes\.txt"\)/);
  assert.doesNotMatch(text, /\/D \(/);
  assert.match(text, /\/F \(notepad\.exe\)/);
  assert.equal(find(out), undefined);
});

test('a quoted path under Users no longer loses its opening quote', () => {
  const pdf = launchPdf('/F (notepad.exe) /P (\\"C:\\\\Users\\\\jdoe\\\\My Notes\\\\todo.txt\\")');
  const text = Buffer.from(writeMetadata(pdf, { removeAll: true })).toString('latin1');
  assert.match(text, /\/P \("todo\.txt"\)/);
});

test('quoted arguments that are no local path stay', () => {
  const pdf = launchPdf('/F (notepad.exe) /P (\\"readme.txt\\")');
  assert.equal(find(pdf), undefined);
  assert.match(Buffer.from(writeMetadata(pdf, { removeAll: true })).toString('latin1'), /\/P \("readme\.txt"\)/);
});
