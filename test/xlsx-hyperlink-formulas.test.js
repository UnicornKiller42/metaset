// An Excel HYPERLINK formula keeps its address in the formula text, not as
// a relationship: =HYPERLINK("C:\Users\jdoe\Documents\Report.docx","Report")
// shows only "Report" in the cell. A local path there, in a cell or in a
// defined name, is reported with the other local links, and "remove
// everything" shortens it to the file name, as for a Word HYPERLINK field.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REPORT = 'C:\\Users\\hal.hyland\\Documents\\Q3\\Report.docx';
const SHARE = '\\\\fs01\\finance\\hal.hyland\\Budget "final".xlsx';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8 })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const lit = (s) => `"${s.replace(/"/g, '""')}"`;
const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

const SHEET = `${XML}<worksheet xmlns="${MAIN}"><sheetData><row r="1">`
  + `<c r="A1" t="str"><f>HYPERLINK(${lit(REPORT)},"Report")</f><v>Report</v></c>`
  + `<c r="A2" t="str"><f>hyperlink( ${esc(lit(`${SHARE}#Sheet1!A1`))} , "Budget")</f><v>Budget</v></c>`
  + '<c r="A3" t="str"><f>HYPERLINK("https://example.com/a","Web")</f><v>Web</v></c>'
  + '<c r="A4"><f>SUM(B1:B3)</f><v>0</v></c>'
  + '</row></sheetData></worksheet>';

const book = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>`
    + `<definedNames><definedName name="Minutes">HYPERLINK(${esc(lit('C:\\Users\\hal.hyland\\Desktop\\Minutes.pdf'))})</definedName><definedName name="Rate">Sheet1!$B$1</definedName></definedNames></workbook>`],
  ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
  ['xl/worksheets/sheet1.xml', SHEET],
]);

test('local paths in HYPERLINK formulas and defined names are reported as local links', () => {
  const w = readOfficeMetadata(book()).warnings.find((x) => x.type === 'local-file-links');
  assert.ok(w, 'a local-file-links note');
  assert.equal(w.count, 3);
  assert.deepEqual(w.parts.sort(), ['xl/workbook.xml', 'xl/worksheets/sheet1.xml']);
  assert.ok(w.targets.includes(REPORT));
});

test('remove everything shortens them to the file name and keeps the rest of each formula', () => {
  const out = writeOfficeMetadata(book(), {}, { removeAll: true });
  const s = text(out, 'xl/worksheets/sheet1.xml');
  assert.match(s, /<f>HYPERLINK\("Report\.docx","Report"\)<\/f>/);
  assert.match(s, /<f>hyperlink\( "Budget ""final""\.xlsx#Sheet1!A1" , "Budget"\)<\/f>/);
  assert.match(s, /<f>HYPERLINK\("https:\/\/example\.com\/a","Web"\)<\/f>/);
  assert.match(s, /<f>SUM\(B1:B3\)<\/f>/);
  assert.match(text(out, 'xl/workbook.xml'), /<definedName name="Minutes">HYPERLINK\("Minutes\.pdf"\)<\/definedName><definedName name="Rate">Sheet1!\$B\$1<\/definedName>/);
  assert.ok(!allText(out).includes('hal.hyland'));
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'local-file-links'), undefined);
});

test('other saves keep the formulas as they are', () => {
  const out = writeOfficeMetadata(book(), { core: { title: 'Q3' } });
  assert.equal(text(out, 'xl/worksheets/sheet1.xml'), SHEET);
});
