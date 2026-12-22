// A Launch action's Windows /P is a command line: arguments, and paths in
// double quotes among them, as in /P (/s "C:\Users\jane.doe\Docs\run.txt").
// readMetadata reported a /P only when it was one path, quoted or not, and
// "Remove everything" left such a line whole or cut it in the middle. Now
// each quoted local path in it is reported, and shortened to its file name
// in its quotes, with the other arguments kept. A quoted web address or
// relative name stays.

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

test('arguments with a quoted local path: the path is reported and shortened', () => {
  const pdf = launchPdf('/F (notepad.exe) /P (/s \\"C:\\\\Users\\\\jane.doe\\\\Docs\\\\run.txt\\")');
  const w = find(pdf);
  assert.ok(w, 'a local-file-links warning');
  assert.deepEqual(w.targets, ['C:\\Users\\jane.doe\\Docs\\run.txt']);
  const text = removed(pdf);
  assert.doesNotMatch(text, /jane|Users|Docs/);
  assert.match(text, /\/P \(\/s "run\.txt"\)/);
  assert.equal(find(writeMetadata(pdf, { removeAll: true })), undefined);
});

test('two quoted local paths are both reported and shortened', () => {
  const pdf = launchPdf('/F (diff.exe) /P (-u \\"\\\\\\\\fs01\\\\team\\\\old plan.txt\\" \\"/Users/qmarlowe/Desktop/new plan.txt\\" -q)');
  const w = find(pdf);
  assert.ok(w);
  assert.deepEqual([...w.targets].sort(), ['/Users/qmarlowe/Desktop/new plan.txt', '\\\\fs01\\team\\old plan.txt']);
  const text = removed(pdf);
  assert.doesNotMatch(text, /fs01|team|jdoe|Desktop/);
  assert.match(text, /\/P \(-u "old plan\.txt" "new plan\.txt" -q\)/);
});

test('a quoted web address or relative name among arguments stays', () => {
  for (const p of ['-o \\"https://example.com/a/b.txt\\"', '/s \\"notes\\\\run.txt\\" \\"readme.txt\\"']) {
    const pdf = launchPdf(`/F (notepad.exe) /P (${p})`);
    assert.equal(find(pdf), undefined, p);
    const want = p.replace(/\\"/g, '"');
    assert.ok(removed(pdf).includes(`/P (${want})`), p);
  }
});

test('a local path next to a web address: only the path is shortened', () => {
  const pdf = launchPdf('/F (tool.exe) /P (\\"https://example.com/x\\" \\"D:\\\\Work\\\\Ann Lee\\\\out.txt\\")');
  assert.deepEqual(find(pdf).targets, ['D:\\Work\\Ann Lee\\out.txt']);
  assert.match(removed(pdf), /\/P \("https:\/\/example\.com\/x" "out\.txt"\)/);
});

test('a /P that is one path, quoted or not, works as before', () => {
  const plain = launchPdf('/F (notepad.exe) /P (C:\\\\Users\\\\jdoe\\\\Documents\\\\minutes.txt)');
  assert.deepEqual(find(plain).targets, ['C:\\Users\\jdoe\\Documents\\minutes.txt']);
  assert.match(removed(plain), /\/P \(minutes\.txt\)/);
  const quoted = launchPdf('/F (notepad.exe) /P (\\"D:\\\\Clients\\\\Smith\\\\Q3 minutes.txt\\")');
  assert.deepEqual(find(quoted).targets, ['D:\\Clients\\Smith\\Q3 minutes.txt']);
  assert.match(removed(quoted), /\/P \("Q3 minutes\.txt"\)/);
  const args = launchPdf('/F (notepad.exe) /P (-n readme.txt)');
  assert.equal(find(args), undefined);
  assert.match(removed(args), /\/P \(-n readme\.txt\)/);
});
