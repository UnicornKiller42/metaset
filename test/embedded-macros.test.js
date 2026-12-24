// A Word, Excel or PowerPoint file can embed a macro-enabled document, such
// as word/embeddings/Microsoft_Excel_Macro-Enabled_Worksheet.xlsm with its own
// xl/vbaProject.bin. The outer file's note and the page say so, naming the
// embedded file and the parts that hold its macros, as they do for the other
// notes carried over from embedded documents; the copy keeps the macros as
// they are.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const VBA = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 5, 6, 7, 8]);
const SHEET = `${XML}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/>`;
const LINKSHEET = `${XML}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>HYPERLINK("C:\\Users\\jdoe\\Documents\\Report.docx","Report")</f></c></row></sheetData></xm:macrosheet>`;

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? new TextEncoder().encode(data) : data, method: 8 })));

const xlsm = ({ vba = true, sheet = false, embed = [] } = {}) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
  ['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets/></workbook>`],
  ['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PR}"></Relationships>`],
  ...(vba ? [['xl/vbaProject.bin', VBA]] : []),
  ...(sheet ? [['xl/macrosheets/sheet1.xml', sheet === 'link' ? LINKSHEET : SHEET]] : []),
  ...embed,
]);

const docx = (embedded) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`],
  ...embedded,
]);

const NAME = 'word/embeddings/Microsoft_Excel_Macro-Enabled_Worksheet.xlsm';
const note = (bytes) => readOfficeMetadata(bytes).warnings.find((x) => x.type === 'embedded-macros');

test('an embedded macro-enabled workbook gives the outer file a note naming it and its VBA project', () => {
  const w = note(docx([[NAME, xlsm()]]));
  assert.ok(w, 'an embedded-macros note');
  assert.deepEqual(w.parts, [NAME]);
  assert.equal(w.count, 1);
  assert.match(w.message, /1 embedded document has macros/);
  assert.ok(w.message.includes(`${NAME} (xl/vbaProject.bin)`), w.message);
  assert.equal(readOfficeMetadata(docx([[NAME, xlsm()]])).warnings.find((x) => x.type === 'macros'), undefined, 'the outer file has none of its own');
});

test('an embedded document without macros gives no such note', () => {
  assert.equal(note(docx([['word/embeddings/Microsoft_Excel_Worksheet.xlsx', xlsm({ vba: false })]])), undefined);
});

test('the list names the first three embedded documents and counts the rest', () => {
  const w = note(docx([1, 2, 3, 4, 5].map((i) => [`word/embeddings/Book${i}.xlsm`, xlsm()])));
  assert.equal(w.count, 5);
  assert.deepEqual(w.parts, ['word/embeddings/Book1.xlsm', 'word/embeddings/Book2.xlsm', 'word/embeddings/Book3.xlsm']);
  assert.match(w.message, /^5 embedded documents have macros: .*; \.\.\.; metaset keeps them\.$/);
});

test('macros two levels down are named by their path', () => {
  const inner = xlsm({ vba: false, embed: [['xl/embeddings/Deep.xlsm', xlsm()]] });
  const w = note(docx([['word/embeddings/Outer.xlsx', inner]]));
  assert.ok(w, 'carried over from the document in between');
  assert.deepEqual(w.parts, ['word/embeddings/Outer.xlsx > xl/embeddings/Deep.xlsm']);
});

test('macro sheets of an embedded workbook: Remove everything shortens their links, and the note says so', () => {
  const w = note(docx([[NAME, xlsm({ vba: false, sheet: true })]]));
  assert.deepEqual(w.shortened, [`${NAME} > xl/macrosheets/sheet1.xml`]);
  assert.match(w.message, /except that Remove everything shortens the paths of links to local files in their macro sheets/);
});

const pageNote = async (bytes) => (await openFile('a.docx', bytes)).hidden.find((x) => x.type === 'embedded-macros');

test('the page names the embedded document next to "document", with the parts that hold its macros', async () => {
  const n = await pageNote(docx([[NAME, xlsm()]]));
  assert.ok(n, 'a note on the page');
  assert.ok(n.text.startsWith(`A document embedded in this one, ${NAME} (macros in xl/vbaProject.bin), has macros, which can name the person who wrote them`), n.text);
  assert.match(n.text, /metaset keeps them as they are; remove them in the app if you don’t need them\.$/);
});

test('the page names at most three parts of a document, then counts the rest', async () => {
  const more = [2, 3].map((i) => [`xl/macrosheets/sheet${i}.xml`, SHEET]);
  const n = await pageNote(docx([[NAME, xlsm({ sheet: true, embed: more })]]));
  assert.ok(n.text.includes(`${NAME} (macros in xl/vbaProject.bin, xl/macrosheets/sheet1.xml, xl/macrosheets/sheet2.xml and one more part), has macros`), n.text);
});

test('the page names the first three documents and counts the rest', async () => {
  const books = (k) => docx(Array.from({ length: k }, (_, i) => [`word/embeddings/Book${i + 1}.xlsm`, xlsm()]));
  const four = await pageNote(books(4));
  assert.ok(four.text.startsWith('4 documents embedded in this one, word/embeddings/Book1.xlsm (macros in xl/vbaProject.bin), word/embeddings/Book2.xlsm (macros in xl/vbaProject.bin), word/embeddings/Book3.xlsm (macros in xl/vbaProject.bin) and one more, have macros, which can name'), four.text);
  const five = await pageNote(books(5));
  assert.match(five.text, /Book3\.xlsm \(macros in xl\/vbaProject\.bin\) and 2 more, have macros, which can name/);
  assert.doesNotMatch(five.text, /Book4/);
});

test('macros two levels down: the count and the message', () => {
  const inner = xlsm({ vba: false, embed: [['xl/embeddings/Deep.xlsm', xlsm()]] });
  const w = note(docx([['word/embeddings/Outer.xlsx', inner]]));
  assert.equal(w.count, 1);
  assert.equal(w.message, '1 embedded document has macros: word/embeddings/Outer.xlsx > xl/embeddings/Deep.xlsm (xl/vbaProject.bin); metaset keeps them.');
});

const sheetOf = (bytes, path) => {
  let z = bytes;
  for (const p of path.slice(0, -1)) z = readZip(z).entries.find((e) => e.name === p).read();
  return new TextDecoder().decode(readZip(z).entries.find((e) => e.name === path.at(-1)).read());
};

test('Remove everything shortens the HYPERLINK of a macro sheet in an embedded document, one and two levels down', () => {
  const one = docx([[NAME, xlsm({ vba: false, sheet: 'link' })]]);
  const two = docx([['word/embeddings/Outer.xlsx', xlsm({ vba: false, embed: [['xl/embeddings/Deep.xlsm', xlsm({ vba: false, sheet: 'link' })]] })]]);
  for (const [src, path] of [[one, [NAME, 'xl/macrosheets/sheet1.xml']], [two, ['word/embeddings/Outer.xlsx', 'xl/embeddings/Deep.xlsm', 'xl/macrosheets/sheet1.xml']]]) {
    assert.match(sheetOf(src, path), /jdoe/);
    assert.match(note(src).message, /except that Remove everything shortens the paths of links to local files in their macro sheets/);
    const kept = sheetOf(writeOfficeMetadata(src, { title: 'x' }), path);
    assert.match(kept, /jdoe/, 'kept without Remove everything');
    const out = sheetOf(writeOfficeMetadata(src, { title: 'x' }, { removeAll: true }), path);
    assert.doesNotMatch(out, /jdoe|Documents/, out);
    assert.match(out, /HYPERLINK\("Report\.docx","Report"\)/, out);
  }
});

test('after Remove everything the page does not count the macros of embedded documents as gone', async () => {
  for (const src of [docx([[NAME, xlsm()]]), docx([[NAME, xlsm({ sheet: 'link' })]])]) {
    const before = (await openFile('a.docx', src)).hidden;
    const after = (await openFile('a.docx', writeOfficeMetadata(src, { title: 'x' }, { removeAll: true }))).hidden;
    assert.ok(after.some((x) => x.type === 'embedded-macros'), 'still noted');
    assert.ok(!hiddenGone(before, after).includes('macros of embedded documents'));
  }
  const src = docx([[NAME, xlsm()]]);
  const before = (await openFile('a.docx', src)).hidden;
  const after = (await openFile('a.docx', writeOfficeMetadata(src, { title: 'x' }, { removeAll: true }))).hidden;
  assert.deepEqual(hiddenGone(before, after), [], 'nothing else to remove there');
});

test('the copy keeps the embedded VBA project byte for byte, also with Remove everything', () => {
  for (const opts of [{}, { removeAll: true }]) {
    const out = writeOfficeMetadata(docx([[NAME, xlsm()]]), { title: 'x' }, opts);
    const e = readZip(out).entries.find((x) => x.name === NAME);
    const v = readZip(e.read()).entries.find((x) => x.name === 'xl/vbaProject.bin');
    assert.ok(v, 'still there');
    assert.deepEqual([...v.read()], [...VBA]);
  }
});
