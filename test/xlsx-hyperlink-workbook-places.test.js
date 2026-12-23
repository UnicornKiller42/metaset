// Excel's HYPERLINK can also go to a place in another workbook, with the
// workbook's path in brackets: =HYPERLINK("[C:\Users\jdoe\Q3\Book2.xlsx]
// Sheet1!A1","Totals"). The path there was taken from the first character
// on, so one on a share or another drive ("[\\fs01\..." or "[D:\Work\...")
// was neither reported nor shortened, and one under Users was cut to
// "Book2.xlsx]Sheet1!A1", a link without its opening bracket. Only the part
// in brackets is the path; it keeps its brackets and the place after them.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8 })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');

const SHEET = `${XML}<worksheet xmlns="${MAIN}"><sheetData><row r="1">`
  + '<c r="A1" t="str"><f>HYPERLINK("[C:\\Users\\jdoe\\Q3\\Book2.xlsx]Sheet1!A1","Totals")</f><v>Totals</v></c>'
  + '<c r="A2" t="str"><f>HYPERLINK("[\\\\fs01\\finance\\jdoe\\Budget.xlsx]Plan","Plan")</f><v>Plan</v></c>'
  + '<c r="A3" t="str"><f>HYPERLINK("[D:\\Work\\jdoe\\Rates.xlsx]\'Q3 Rates\'!B2")</f><v>x</v></c>'
  + '<c r="A4" t="str"><f>HYPERLINK("[Book3.xlsx]Sheet1!A1","Here")</f><v>Here</v></c>'
  + '<c r="A5" t="str"><f>HYPERLINK("#Sheet1!A1","Top")</f><v>Top</v></c>'
  + '</row></sheetData></worksheet>';

const book = () => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${MAIN}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`],
  ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`],
  ['xl/worksheets/sheet1.xml', SHEET],
]);

test('the workbook path in brackets is reported, on a share or another drive too', () => {
  const w = readOfficeMetadata(book()).warnings.find((x) => x.type === 'local-file-links');
  assert.ok(w, 'a local-file-links note');
  assert.equal(w.count, 3);
  assert.deepEqual(w.targets, ['C:\\Users\\jdoe\\Q3\\Book2.xlsx', 'D:\\Work\\jdoe\\Rates.xlsx', '\\\\fs01\\finance\\jdoe\\Budget.xlsx']);
});

test('remove everything shortens it to the file name and keeps the brackets and the place', () => {
  const out = writeOfficeMetadata(book(), {}, { removeAll: true });
  const s = text(out, 'xl/worksheets/sheet1.xml');
  assert.match(s, /<f>HYPERLINK\("\[Book2\.xlsx\]Sheet1!A1","Totals"\)<\/f>/);
  assert.match(s, /<f>HYPERLINK\("\[Budget\.xlsx\]Plan","Plan"\)<\/f>/);
  assert.match(s, /<f>HYPERLINK\("\[Rates\.xlsx\]'Q3 Rates'!B2"\)<\/f>/);
  assert.match(s, /<f>HYPERLINK\("\[Book3\.xlsx\]Sheet1!A1","Here"\)<\/f><v>Here<\/v><\/c><c r="A5" t="str"><f>HYPERLINK\("#Sheet1!A1","Top"\)<\/f>/);
  assert.ok(!/jdoe|fs01/.test(allText(out)));
  assert.equal(readOfficeMetadata(out).warnings.find((x) => x.type === 'local-file-links'), undefined);
  assert.deepEqual(writeOfficeMetadata(out, {}, { removeAll: true }), out);
});

test('other saves keep the formulas as they are', () => {
  const out = writeOfficeMetadata(book(), { core: { title: 'Q3' } });
  assert.equal(text(out, 'xl/worksheets/sheet1.xml'), SHEET);
});
