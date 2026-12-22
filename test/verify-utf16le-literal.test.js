// Some PDF writers put text strings in UTF-16LE after an FF FE mark, which
// metaset reads. A copied literal string in UTF-16LE is written with its
// zero bytes as \000, as one in UTF-16BE is: the read-back check finds an
// old value there too, and does not call it gone.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { checkGone, textForms } from '../src/verify.js';
import { makePdf, stream } from './helpers.js';

const LE = '(\\377\\376J\\000\\366\\000r\\000g\\000)';

// The author in Info and on a comment, both in UTF-16LE.
const commentedPdf = () => makePdf([{
  objects: [
    [1, '<< /Type /Catalog /Pages 2 0 R >>'],
    [2, '<< /Type /Pages /Kids [3 0 R] /Count 1 >>'],
    [3, '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Annots [5 0 R] >>'],
    [4, stream('', 'q Q')],
    [5, `<< /Type /Annot /Subtype /Text /Rect [0 0 10 10] /T ${LE} /Contents (note) >>`],
    [9, `<< /Author ${LE} >>`],
  ],
  trailer: '/Root 1 0 R /Info 9 0 R',
}]);

test('a UTF-16LE author is read', () => {
  assert.equal(readMetadata(commentedPdf()).info.Author, 'Jörg');
});

test('the read-back check finds it in a copied UTF-16LE literal string', () => {
  const out = writeMetadata(commentedPdf(), { info: { Author: null } });
  assert.equal(readMetadata(out).info.Author, undefined);
  const [r] = checkGone(out, ['Jörg']);
  assert.ok(r.found.length, 'the comment still names Jörg');
});

test('the escaped UTF-16LE forms are among the text forms', () => {
  assert.ok(textForms('Jörg').includes('J\\000ö\\000r\\000g\\000'));
});
