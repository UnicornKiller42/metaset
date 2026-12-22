// A Windows command line escapes a double quote inside a quoted argument
// with a backslash (\"), as in /P (-m "say \"hi\"" "C:\Users\jdoe\x.txt").
// Pairing every two double quotes took the escaped one for the end of the
// argument, so a quoted path after it was out of step: neither reported nor
// shortened. A backslash before a quote now escapes it, unless the quote
// ends the argument (a folder written "C:\Docs\").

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

test('a quoted path after an escaped quote is reported and shortened', () => {
  for (const before of ['-m \\"a \\\\\\"b\\"', '-m \\"say \\\\\\"hi\\\\\\"\\"']) {
    const pdf = launchPdf(`/F (notepad.exe) /P (${before} \\"C:\\\\Users\\\\jdoe\\\\x.txt\\")`);
    assert.deepEqual(find(pdf)?.targets, ['C:\\Users\\jdoe\\x.txt'], before);
    const text = removed(pdf);
    assert.doesNotMatch(text, /jdoe|Users/, before);
    assert.match(text, /"x\.txt"\)/, before);
    assert.equal(find(writeMetadata(pdf, { removeAll: true })), undefined, before);
  }
});

test('a quote after a folder\'s last backslash still ends it', () => {
  const pdf = launchPdf('/F (tool.exe) /P (\\"D:\\\\Work\\\\Ann Lee\\\\out.txt\\" -o \\"C:\\\\Temp\\\\\\" -q)');
  assert.deepEqual([...find(pdf).targets].sort(), ['C:\\Temp\\', 'D:\\Work\\Ann Lee\\out.txt']);
  assert.doesNotMatch(removed(pdf), /Ann Lee/);
});
