// "Remove everything" renames the personal views in an embedded workbook's
// xl/workbook.xml. That part must still lose the folder Excel last saved the
// workbook in (x15ac:absPath) and the name on its reservation (fileSharing
// userName), which are taken out of the same part.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const X15AC = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac';
const G1 = '{AAAAAAAA-1111-0000-0000-000000000001}';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const types = (main) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/></Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const xlsx = () => zip([
  ['[Content_Types].xml', types('xl/workbook.xml')], ['_rels/.rels', rels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}" xmlns:mc="${MC}" xmlns:x15ac="${X15AC}">`
    + '<fileSharing userName="Rita Reserver"/>'
    + `<mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="C:\\Users\\jane.doe\\Shared\\Budget\\"/></mc:Choice></mc:AlternateContent>`
    + '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><customWorkbookViews>'
    + `<customWorkbookView name="Jane Doe - Personal View" guid="${G1}" personalView="1" windowWidth="1000" windowHeight="600" activeSheetId="1"/>`
    + '</customWorkbookViews></workbook>'],
  ['xl/worksheets/sheet1.xml', `${XML}<worksheet xmlns="${MAIN}"><sheetData/><customSheetViews><customSheetView guid="${G1}"/></customSheetViews></worksheet>`],
]);

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const INNER = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
const outer = () => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p/></w:body></w:document>`],
  [INNER, xlsx()],
]);
const innerBook = (out) => {
  const inner = readZip(out).entries.find((e) => e.name === INNER).read();
  return new TextDecoder().decode(readZip(inner).entries.find((e) => e.name === 'xl/workbook.xml').read());
};

test('Remove everything renames the view and still takes out the saved folder and the reservation', () => {
  const out = writeOfficeMetadata(outer(), {}, { removeAll: true });
  const book = innerBook(out);
  assert.match(book, /name="Author - Personal View"/);
  assert.ok(!book.includes('jane.doe'), 'the saved folder is gone');
  assert.ok(!book.includes('Rita Reserver'), 'the reservation name is gone');
  assert.ok(!new TextDecoder().decode(readZip(out).entries.find((e) => e.name === INNER).read()).includes('jane.doe'));
});

test('nothing about the embedded workbook is left to report', () => {
  const plain = writeOfficeMetadata(outer(), {}, { removeAll: true });
  assert.equal(readOfficeMetadata(plain).warnings.find((x) => x.type === 'embedded-documents'), undefined);
});
