// A package can hold two entries with the same name, such as two
// word/embeddings/Book.xlsm, each a workbook with macros. The note on the
// macros of embedded documents listed that name twice and counted two
// documents. It now names each file once, with the parts that hold macros in
// either copy, and counts names, not entries.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata } from '../src/office.js';
import { writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const VBA = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 5, 6, 7, 8]);
const SHEET = `${XML}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/>`;

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? new TextEncoder().encode(data) : data, method: 8 })));

const xlsm = ({ vba = true, sheet = false, embed = [] } = {}) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets/></workbook>`],
  ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PR}"></Relationships>`],
  ...(vba ? [['xl/vbaProject.bin', VBA]] : []),
  ...(sheet ? [['xl/macrosheets/sheet1.xml', SHEET]] : []),
  ...embed,
]);

const docx = (embedded) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`],
  ...embedded,
]);

const NAME = 'word/embeddings/Book.xlsm';
const note = (bytes) => readOfficeMetadata(bytes).warnings.find((x) => x.type === 'embedded-macros');

test('two entries with one name are listed once, with the parts of both', () => {
  const w = note(docx([[NAME, xlsm()], [NAME, xlsm({ vba: false, sheet: true })]]));
  assert.equal(w.count, 1);
  assert.deepEqual(w.parts, [NAME]);
  assert.ok(w.message.startsWith(`1 embedded document has macros: ${NAME} (xl/vbaProject.bin, xl/macrosheets/sheet1.xml); metaset keeps them`), w.message);
});

test('the same name two levels down is listed once too, and other names still are', () => {
  const outer = xlsm({ vba: false, embed: [['xl/embeddings/Deep.xlsm', xlsm()]] });
  const w = note(docx([['word/embeddings/Outer.xlsx', outer], ['word/embeddings/Outer.xlsx', outer], [NAME, xlsm()]]));
  assert.equal(w.count, 2);
  assert.deepEqual(w.parts, ['word/embeddings/Outer.xlsx > xl/embeddings/Deep.xlsm', NAME]);
});

test('the page names the file once', async () => {
  const n = (await openFile('a.docx', docx([[NAME, xlsm()], [NAME, xlsm()]]))).hidden.find((x) => x.type === 'embedded-macros');
  assert.ok(n.text.startsWith(`A document embedded in this one, ${NAME} (macros in xl/vbaProject.bin), has macros,`), n.text);
});
