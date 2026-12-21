// A tracked change to a table row's property exceptions (w:tblPrExChange,
// written when a row's own borders or shading change with Track Changes on)
// names its author as every other tracked change does, also in a header.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const ROW = '<w:tbl><w:tr><w:tblPrEx><w:tblBorders/><w:tblPrExChange w:id="5" w:author="Tobias Tablewright" w:date="2021-01-01T00:00:00Z"><w:tblPrEx/></w:tblPrExChange></w:tblPrEx>'
  + '<w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const docx = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/></Relationships>`],
  ['word/header1.xml', `${XML}<w:hdr ${W}>${ROW}<w:p/></w:hdr>`],
]);
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

test('a table exception change in a header is reported with its author', () => {
  const w = readOfficeMetadata(docx()).warnings.find((x) => x.type === 'tracked-change-authors');
  assert.ok(w, 'a tracked-change-authors note');
  assert.deepEqual(w.names, ['Tobias Tablewright']);
  assert.deepEqual(w.parts, ['word/header1.xml']);
});

test('trackedChangeAuthors puts the new name on it and the change stays', () => {
  const header = text(writeOfficeMetadata(docx(), {}, { trackedChangeAuthors: 'Pat Newname' }), 'word/header1.xml');
  assert.match(header, /<w:tblPrExChange w:id="5" w:author="Pat Newname" w:date="2021-01-01T00:00:00Z">/);
  assert.ok(!header.includes('Tobias Tablewright'));
});
