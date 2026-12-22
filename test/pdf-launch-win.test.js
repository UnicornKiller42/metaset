// A Launch action's Windows parameters (/Win) can name a folder (/D, the
// folder to start in) and a file to open (/P) on the author's computer, as
// well as the program (/F). readMetadata reports their local paths;
// "Remove everything" shortens /P to the file name, as it does /F, and
// leaves /D out: a folder has no file name, and its last part can be the
// user's own name (C:\Users\jdoe).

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
const WIN = '/F (notepad.exe) /D (C:\\\\Users\\\\jdoe\\\\Documents) /P (C:\\\\Users\\\\jdoe\\\\Documents\\\\minutes.txt) /O (open)';
const find = (pdf) => readMetadata(pdf).warnings.find((w) => w.type === 'local-file-links');

test('the folder and the file a Launch action names for Windows are reported', () => {
  const w = find(launchPdf(WIN));
  assert.ok(w, 'a local-file-links warning');
  assert.equal(w.count, 1, 'one action');
  assert.deepEqual(w.targets, ['C:\\Users\\jdoe\\Documents', 'C:\\Users\\jdoe\\Documents\\minutes.txt']);
});

test('"Remove everything" shortens /P and leaves /D out', () => {
  const out = writeMetadata(launchPdf(WIN), { removeAll: true });
  const text = Buffer.from(out).toString('latin1');
  assert.doesNotMatch(text, /jdoe|Users/);
  assert.match(text, /\/P \(minutes\.txt\)/);
  assert.doesNotMatch(text, /\/D \(/);
  assert.match(text, /\/F \(notepad\.exe\)/);
  assert.match(text, /\/O \(open\)/);
  assert.equal(find(out), undefined);
});

test('a /D or /P that is no local path stays, and other saves keep them', () => {
  const plain = launchPdf('/F (notepad.exe) /D (.) /P (-n readme.txt)');
  assert.equal(find(plain), undefined);
  const text = Buffer.from(writeMetadata(plain, { removeAll: true })).toString('latin1');
  assert.match(text, /\/D \(\.\)/);
  assert.match(text, /\/P \(-n readme\.txt\)/);
  const kept = Buffer.from(writeMetadata(launchPdf(WIN), { info: { Title: 'x' } })).toString('latin1');
  assert.match(kept, /jdoe/);
});
