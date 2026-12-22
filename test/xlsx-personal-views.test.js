// A shared workbook keeps a personal view for each person who opened it:
// <customWorkbookView name="Jane Doe - Personal View" guid=... personalView="1"/>
// in xl/workbook.xml, and a <customSheetView guid=...> with the same guid in
// each sheet. The view's name starts with the person's name. The note lists
// these people next to the rest; "Remove everything" puts "Author" in place
// of the name in an embedded workbook, as in its revision history, and keeps
// the views and their guids, so each sheet still finds its view.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const G1 = '{AAAAAAAA-1111-0000-0000-000000000001}';
const G2 = '{AAAAAAAA-2222-0000-0000-000000000002}';
const G3 = '{AAAAAAAA-3333-0000-0000-000000000003}';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const types = (main) => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
  + `<Override PartName="/${main}" ContentType="application/xml"/></Types>`;
const rels = (main) => `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`;

const xlsx = () => zip([
  ['[Content_Types].xml', types('xl/workbook.xml')], ['_rels/.rels', rels('xl/workbook.xml')],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><customWorkbookViews>`
    + `<customWorkbookView name="Jane Doe - Personal View" guid="${G1}" mergeInterval="0" personalView="1" windowWidth="1000" windowHeight="600" activeSheetId="1"/>`
    + `<customWorkbookView name="Rick O&apos;Shea - Personal View" guid="${G2}" personalView="true" windowWidth="1000" windowHeight="600" activeSheetId="1"/>`
    + `<customWorkbookView name="Print setup" guid="${G3}" windowWidth="1000" windowHeight="600" activeSheetId="1"/>`
    + '</customWorkbookViews></workbook>'],
  ['xl/worksheets/sheet1.xml', `${XML}<worksheet xmlns="${MAIN}"><sheetData/><customSheetViews>`
    + `<customSheetView guid="${G1}" topLeftCell="A1"/><customSheetView guid="${G2}" scale="80"/><customSheetView guid="${G3}"/>`
    + '</customSheetViews></worksheet>'],
]);

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const INNER = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
const outer = (inner) => zip([
  ['[Content_Types].xml', types('word/document.xml')], ['_rels/.rels', rels('word/document.xml')],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p/></w:body></w:document>`],
  [INNER, inner],
]);
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const views = (t, tag) => [...t.matchAll(new RegExp(`<${tag}\\b[^>]*>`, 'g'))].map((m) => m[0]);
const attr = (tag, k) => new RegExp(`\\s${k}="([^"]*)"`).exec(tag)?.[1];

test('the note names the people whose personal views the workbook keeps, not other custom views', () => {
  const w = readOfficeMetadata(xlsx()).warnings.find((x) => x.type === 'people' && x.parts.includes('xl/workbook.xml'));
  assert.ok(w, 'a people note on the workbook');
  assert.deepEqual(w.names, ['Jane Doe', "Rick O'Shea"]);
});

test('an embedded workbook with personal views is listed as naming them', () => {
  const before = readOfficeMetadata(outer(xlsx())).warnings.find((x) => x.type === 'embedded-documents');
  assert.ok(before, 'an embedded-documents note');
  assert.deepEqual(before.keptNames, ['Jane Doe', "Rick O'Shea"]);
});

test('Remove everything puts "Author" in the view names and keeps the views and their guids', () => {
  const out = writeOfficeMetadata(outer(xlsx()), {}, { removeAll: true });
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'embedded-documents'), undefined, 'nothing left to report');
  const inner = readZip(out).entries.find((e) => e.name === INNER).read();
  const book = views(text(inner, 'xl/workbook.xml'), 'customWorkbookView');
  assert.deepEqual(book.map((t) => attr(t, 'name')), ['Author - Personal View', 'Author - Personal View', 'Print setup']);
  assert.deepEqual(book.map((t) => attr(t, 'guid')), [G1, G2, G3]);
  assert.deepEqual(book.map((t) => attr(t, 'personalView')), ['1', 'true', undefined]);
  const sheet = views(text(inner, 'xl/worksheets/sheet1.xml'), 'customSheetView');
  assert.deepEqual(sheet.map((t) => attr(t, 'guid')), [G1, G2, G3]);
  assert.ok(!new TextDecoder().decode(inner).includes('Doe'));
});

test('other saves keep the names', () => {
  const out = writeOfficeMetadata(outer(xlsx()), {}, {});
  const inner = readZip(out).entries.find((e) => e.name === INNER).read();
  assert.match(text(inner, 'xl/workbook.xml'), /name="Jane Doe - Personal View"/);
});
