// A shared workbook's revision history names who saved each revision
// (header userName), the list of users (userInfo name) and who changed a
// comment (rcmt author). Other names there are a defined name (rdn name) or a
// sheet that was added (ris name): not people. The note lists only the
// people, the same names "Remove everything" puts "Author" on in an
// embedded workbook, so nothing is left to report after it.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const types = (main) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/></Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const xlsx = () => zip([
  ['[Content_Types].xml', types('xl/workbook.xml')], ['_rels/.rels', rels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}"><sheets><sheet name="Sheet1" sheetId="1"/></sheets></workbook>`],
  ['xl/revisions/revisionHeaders.xml', `${XML}<headers xmlns="${MAIN}" xmlns:r="${R}" guid="{AAAAAAAA-0000-0000-0000-000000000001}"><header guid="{AAAAAAAA-0000-0000-0000-000000000001}" dateTime="2021-02-03T04:05:06" maxSheetId="3" userName="Rhea Revisor" r:id="rId1"><sheetIdMap count="1"><sheetId val="1"/></sheetIdMap></header></headers>`],
  ['xl/revisions/userNames.xml', `${XML}<users xmlns="${MAIN}" count="1"><userInfo guid="{BBBBBBBB-0000-0000-0000-000000000001}" name="Uli Userlist" id="123" dateTime="2021-02-03T04:05:06"/></users>`],
  ['xl/revisions/revisionLog1.xml', `${XML}<revisions xmlns="${MAIN}"><rcmt sheetId="1" cell="A1" guid="{CCCCCCCC-0000-0000-0000-000000000001}" action="add" author="Cass Commentor"/>`
    + '<rdn rId="2" localSheetId="1" customView="1" name="Print_Area" oldFunction="1"/><ris rId="3" sheetId="2" name="Budget 2021"/></revisions>'],
]);

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const outer = (inner) => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p/></w:body></w:document>`],
  ['word/embeddings/Microsoft_Excel_Worksheet.xlsx', inner],
]);

test('the note names the people in the revision history, not a defined name or a sheet', () => {
  const w = readOfficeMetadata(xlsx()).warnings.find((x) => x.type === 'tracked-change-authors');
  assert.ok(w, 'a tracked-change-authors note');
  assert.deepEqual(w.names, ['Rhea Revisor', 'Uli Userlist', 'Cass Commentor']);
});

test('after Remove everything, an embedded workbook names no one', () => {
  const bytes = outer(xlsx());
  const before = readOfficeMetadata(bytes).warnings.find((x) => x.type === 'embedded-documents');
  assert.deepEqual(before.keptNames, ['Rhea Revisor', 'Uli Userlist', 'Cass Commentor']);
  const out = writeOfficeMetadata(bytes, {}, { removeAll: true });
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'embedded-documents'), undefined, 'nothing left to report');
});
