// A file specification can hold related files (/RF) next to its file data
// (/EF): arrays of further embedded file streams, such as a Mac file's
// resource fork. Removing the attached files takes them out too.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { makePdf, pages, stream, findValue, openPdf } from './helpers.js';

// A link that opens an attached file, given by a file specification with
// its data and one related file.
const pdf = () => {
  const ps = pages(['Related']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [20 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'], ...ps,
      [20, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /F 21 0 R >> >>'],
      [21, '<< /Type /Filespec /F (plan.txt) /EF << /F 22 0 R >> /RF << /F 23 0 R >> >>'],
      [22, stream('/Type /EmbeddedFile', 'made-up-main-data', { flate: true })],
      [23, '[(plan.txt) 24 0 R]'],
      [24, stream('/Type /EmbeddedFile', 'made-up-related-data', { flate: true })],
    ],
    trailer: '/Root 1 0 R',
  }]);
};

test('removeEmbeddedFiles leaves out the related files of a file specification', async () => {
  const out = writeMetadata(pdf(), { removeEmbeddedFiles: true });
  assert.equal(findValue(out, 'made-up-main-data').length, 0);
  assert.equal(findValue(out, 'made-up-related-data').length, 0);
  assert.ok(findValue(out, 'plan.txt').length, 'the link keeps the file name');
  assert.equal(readMetadata(out).pageCount, 1);
  const doc = await openPdf(out);
  assert.equal(doc.numPages, 1);
  await (doc.destroy ? doc.destroy() : doc.loadingTask.destroy());
});

test('without the option the related files stay', () => {
  const out = writeMetadata(pdf(), {});
  assert.ok(findValue(out, 'made-up-related-data').length);
});
