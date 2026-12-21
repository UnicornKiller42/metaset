// PDF dates in two forms apps wrote by mistake: seconds with a fraction
// (D:20240203101112.123+01'00'), and old Acrobat's year 2000 problem,
// which wrote 2001 as D:19101... ("19" and the years since 1900). Both are
// read as the dates they mean, and a saved copy writes them the standard way.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readMetadata, writeMetadata } from '../src/pdf.js';
import { isOddPdfDate, parsePdfDate, pdfDateToIso } from '../src/text.js';
import { makePdf, pages } from './helpers.js';

const oddPdf = () => makePdf([{
  objects: [
    [1, '<< /Type /Catalog /Pages 2 0 R >>'],
    ...pages(['Dates']),
    [5, "<< /Author (A) /CreationDate (D:20240203101112.123+01'00') /ModDate (D:191011231235959Z) >>"],
  ],
  trailer: '/Root 1 0 R /Info 5 0 R',
}]);

describe('PDF dates in mistaken forms', () => {
  test('a fraction of a second is read and dropped', () => {
    assert.equal(pdfDateToIso("D:20240203101112.123+01'00'"), '2024-02-03T10:11:12+01:00');
    assert.equal(pdfDateToIso('D:20240203101112,5Z'), '2024-02-03T10:11:12Z');
    assert.equal(pdfDateToIso('D:20240203101112.5'), '2024-02-03T10:11:12');
    // Only after the seconds.
    assert.equal(parsePdfDate('D:202402.5'), null);
  });

  test("old Acrobat's five-digit year is 1900 plus its last three digits", () => {
    assert.equal(pdfDateToIso('D:191011231235959Z'), '2001-12-31T23:59:59Z');
    assert.equal(pdfDateToIso("D:191000101120000+01'00'"), '2000-01-01T12:00:00+01:00');
    assert.equal(pdfDateToIso('D:1910203'), '2002-03-01T00:00:00');
    // Real dates in the 1910s and 1920s stay as they are.
    assert.equal(pdfDateToIso('D:19101231235959Z'), '1910-12-31T23:59:59Z');
    assert.equal(pdfDateToIso('D:19250601'), '1925-06-01T00:00:00');
    // Other odd digit counts are still not dates.
    assert.equal(parsePdfDate('D:2024010203040'), null);
    assert.equal(parsePdfDate('D:202401020304050'), null);
  });

  test('only the mistaken forms count as odd', () => {
    for (const s of ["D:20240203101112.123+01'00'", 'D:191011231235959Z', 'D:1910203']) assert.ok(isOddPdfDate(s), s);
    for (const s of ["D:20240203101112+01'00'", 'D:19101231235959Z', 'D:2024', 'nonsense', '']) assert.ok(!isOddPdfDate(s), s);
  });

  test('the report shows them as dates', () => {
    const { info } = readMetadata(oddPdf());
    assert.equal(info.CreationDate, '2024-02-03T10:11:12+01:00');
    assert.equal(info.ModDate, '2001-12-31T23:59:59Z');
  });

  test('a saved copy writes them the standard way, in Info and XMP', () => {
    const out = writeMetadata(oddPdf(), { info: { Author: 'B' } });
    const text = Buffer.from(out).toString('latin1');
    assert.match(text, /\/CreationDate \(D:20240203101112\+01'00'\)/);
    assert.match(text, /\/ModDate \(D:20011231235959Z\)/);
    assert.ok(!text.includes('.123'));
    assert.ok(!text.includes('D:19101'));
    const back = readMetadata(out);
    assert.equal(back.info.CreationDate, '2024-02-03T10:11:12+01:00');
    assert.equal(back.info.ModDate, '2001-12-31T23:59:59Z');
    assert.match(text, /<xmp:CreateDate>2024-02-03T10:11:12\+01:00</);
    assert.match(text, /<xmp:ModifyDate>2001-12-31T23:59:59Z</);
  });

  test('a date in the standard form is kept byte for byte', () => {
    const pdf = makePdf([{
      objects: [[1, '<< /Type /Catalog /Pages 2 0 R >>'], ...pages(['x']), [5, "<< /CreationDate (D:20240203101112+01'00) >>"]],
      trailer: '/Root 1 0 R /Info 5 0 R',
    }]);
    const text = Buffer.from(writeMetadata(pdf, { info: { Author: 'B' } })).toString('latin1');
    assert.match(text, /\/CreationDate \(D:20240203101112\+01'00\)/);
  });
});
