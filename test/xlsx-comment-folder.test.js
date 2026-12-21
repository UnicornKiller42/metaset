// openpyxl, and so pandas and many Python reports, keep a sheet's notes in
// xl/comments/comment1.xml rather than Excel's xl/comments1.xml. Their
// authors are reported and renamed there too.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';

const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function openpyxlBook() {
  return writeZip([
    ['[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '<Override PartName="/xl/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>'],
    ['_rels/.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Sheet" sheetId="1" r:id="rId1"/></sheets></workbook>`],
    ['xl/_rels/workbook.xml.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
    ['xl/worksheets/sheet1.xml', `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Total</t></is></c></row></sheetData></worksheet>`],
    ['xl/worksheets/_rels/sheet1.xml.rels', `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="comments" Type="${REL}/comments" Target="/xl/comments/comment1.xml"/></Relationships>`],
    ['xl/comments/comment1.xml', `${DECL}<comments xmlns="${MAIN}"><authors><author>Olivia Pyman</author></authors><commentList><comment ref="A1" authorId="0"><text><t>check the total</t></text></comment></commentList></comments>`],
  ].map(([name, data]) => ({ name, data })));
}

const part = (bytes, name) => Buffer.from(readZip(bytes).entries.find((e) => e.name === name).read()).toString('utf8');

test('notes in xl/comments/ name their authors', () => {
  const w = readOfficeMetadata(openpyxlBook()).warnings.find((x) => x.type === 'comment-authors');
  assert.ok(w, 'a comment-authors note');
  assert.deepEqual(w.names, ['Olivia Pyman']);
  assert.deepEqual(w.parts, ['xl/comments/comment1.xml']);
});

test('the comment name fix renames authors in xl/comments/', () => {
  const out = writeOfficeMetadata(openpyxlBook(), {}, { commentAuthors: 'Grace Newauthor' });
  const c = part(out, 'xl/comments/comment1.xml');
  assert.match(c, /<author>Grace Newauthor<\/author>/);
  assert.match(c, /check the total/);
  // The saved file is deflated: look for the old name in every unpacked part.
  for (const e of readZip(out).entries) assert.ok(!Buffer.from(e.read()).includes('Olivia Pyman'), `the old name in ${e.name}`);
});
