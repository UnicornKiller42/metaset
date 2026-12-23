// A broken part in a document embedded in another (a workbook in a docx's
// word/embeddings/) was not in the outer file's notes, so nobody was told
// that part could not be checked. The outer file now has one warning for
// all of its embedded documents' broken parts: each file and its parts
// apart, the first few of each named, and a count of the rest. The note
// counts parts of a kind as shown, says "that part" for one only, shortens
// very long names, and says properties are written anew only when the
// copy's options surely do so. The copy doesn't change.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { hiddenNotes } from '../src/ui-formats.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PAD = `<!-- ${'filler text '.repeat(40)} -->`;
const MAIN = { xlsx: 'xl/workbook.xml', docx: 'word/document.xml' };
const TYPE = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
};
const CORE = `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Alice</dc:creator>${PAD}</cp:coreProperties>`;
const APP = `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>Acme</Company>${PAD}</Properties>`;
const enc = (s) => (typeof s === 'string' ? new TextEncoder().encode(s) : s);

// props: a docProps/core.xml that names an author and an app.xml that names
// a company, so the copy cleans the package (and writes its properties
// anew) when it is embedded, even with one of them broken. main: the main
// part's XML.
const pkg = (kind, names, extra = [], { props = false, main } = {}) => new Uint8Array(writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/${MAIN[kind]}" ContentType="${TYPE[kind]}"/></Types>`],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${MAIN[kind]}"/><Relationship Id="rId2" Type="${R}/extended-properties" Target="docProps/app.xml"/>${props ? `<Relationship Id="rId3" Type="${PR}/metadata/core-properties" Target="docProps/core.xml"/>` : ''}</Relationships>`],
  ...[...new Set([MAIN[kind], ...names])].map((n) => [n, props && n === 'docProps/app.xml' ? APP : main && n === MAIN[kind] ? `${XML}${main}` : `${XML}<x>${PAD}</x>`]),
  ...(props ? [['docProps/core.xml', CORE]] : []),
  ...extra,
].map(([name, data]) => ({ name, data: enc(data), method: 8, time: 0x6000, date: 0x5a21 }))));

// Breaks the stored data, so the CRC check fails when the part is read.
const broken = (bytes, ...names) => {
  for (const name of names) {
    const e = readZip(bytes).entries.find((x) => x.name === name);
    bytes.fill(0xff, e.rawEnd - 20, e.rawEnd - 4);
  }
  return bytes;
};
const unreadable = (m) => m.warnings.filter((w) => w.type === 'unreadable-part');
const embedded = (m) => unreadable(m).filter((w) => w.embedded);
const note = (m) => hiddenNotes(m.warnings, m.kind).find((n) => n.type === 'unreadable-part')?.text;
const entry = (bytes, name) => readZip(bytes).entries.find((x) => x.name === name);

const BOOK = 'word/embeddings/Microsoft_Excel_Worksheet.xlsx';
const SHEETS = ['xl/workbook.xml', 'xl/sharedStrings.xml', 'xl/comments1.xml', 'xl/worksheets/sheet1.xml', 'docProps/app.xml'];
const workbook = (bad = [], opts) => broken(pkg('xlsx', SHEETS, [], opts), ...bad);

test('a broken part of an embedded workbook is in the outer note, its file and part apart', () => {
  const m = readOfficeMetadata(pkg('docx', ['docProps/app.xml'], [[BOOK, workbook(['xl/workbook.xml'])]]));
  const w = unreadable(m);
  assert.equal(w.length, 1);
  assert.equal(w[0].embedded, true);
  assert.equal(w[0].props, undefined);
  assert.deepEqual(w[0].files, [{ file: BOOK, parts: ['xl/workbook.xml'], count: 1 }]);
  assert.equal(w[0].fileCount, 1);
  assert.deepEqual(w[0].parts, [BOOK]);
  assert.match(w[0].message, /^could not read parts of 1 embedded document: word\/embeddings\/Microsoft_Excel_Worksheet\.xlsx \(xl\/workbook\.xml\)$/);
  assert.equal(note(m), `metaset couldn't read the part xl/workbook.xml of the embedded file ${BOOK}, so it can't tell whether that part names anyone. Open the file in the app that made it to check.`);
});

test('a part or file named with " > " stays whole', () => {
  const inner = broken(pkg('xlsx', ['xl/comments1 > x.xml']), 'xl/comments1 > x.xml');
  const name = 'word/embeddings/a > b.xlsx';
  const m = readOfficeMetadata(pkg('docx', [], [[name, inner]]));
  assert.deepEqual(embedded(m)[0].files, [{ file: name, parts: ['xl/comments1 > x.xml'], count: 1 }]);
  const notes = hiddenNotes(m.warnings, m.kind).find((n) => n.type === 'unreadable-part');
  assert.equal(notes.text, `metaset couldn't read the part xl/comments1 > x.xml of the embedded file ${name}, so it can't tell whether that part names anyone. Open the file in the app that made it to check.`);
  // Both quoted from the file, each a part of the note of its own.
  assert.deepEqual(notes.parts.filter((p) => typeof p !== 'string').map((p) => p.value), ['xl/comments1 > x.xml', name]);
});

test('an embedded file\'s broken properties with another part are named as its own, with the advice', () => {
  const m = readOfficeMetadata(pkg('docx', ['docProps/app.xml'], [[BOOK, workbook(['docProps/app.xml', 'xl/comments1.xml'], { props: true })]]));
  assert.deepEqual(embedded(m)[0].files, [{ file: BOOK, parts: ['docProps/app.xml', 'xl/comments1.xml'], count: 2 }]);
  const text = note(m);
  assert.match(text, /the document properties and the part xl\/comments1\.xml of the embedded file/);
  assert.match(text, /Open the file in the app that made it to check\.$/);
  assert.doesNotMatch(text, /application properties|If you change the names/);
});

test('an embedded file whose only broken parts are properties the copy writes anew gets no advice to check', () => {
  for (const bad of [['docProps/app.xml'], ['docProps/core.xml']]) {
    const outer = pkg('docx', [], [[BOOK, workbook(bad, { props: true })]]);
    const m = readOfficeMetadata(outer);
    const w = embedded(m)[0];
    assert.deepEqual([w.files, w.fileCount, w.propsFiles, w.propsFileCount, w.propsKeep], [[], 0, [{ file: BOOK, parts: bad, count: 1 }], 1, []]);
    assert.equal(note(m), `metaset couldn't read the document properties of the embedded file ${BOOK}, so it can't show them. metaset writes them anew in the new copy, so none of the old values carry over.`);
    // As the outer file's own properties note words it, and true: the copy has them anew.
    for (const opts of [{}, { removeAll: true }]) {
      const out = writeOfficeMetadata(outer.slice(), { title: 'T' }, opts);
      assert.deepEqual(unreadable(readOfficeMetadata(out)), []);
    }
  }
});

test('properties the copy keeps as they are still get the advice', () => {
  // Nothing else in it to clean, so the embedded workbook is copied as it is.
  const outer = pkg('docx', [], [[BOOK, workbook(['docProps/app.xml'])]]);
  const m = readOfficeMetadata(outer);
  assert.deepEqual(embedded(m)[0].files, [{ file: BOOK, parts: ['docProps/app.xml'], count: 1 }]);
  assert.equal(note(m), `metaset couldn't read the document properties of the embedded file ${BOOK}, so it can't tell whether that part names anyone. Open the file in the app that made it to check.`);
  const out = writeOfficeMetadata(outer.slice(), { title: 'T' }, {});
  assert.deepEqual(entry(out, BOOK).read(), entry(outer, BOOK).read());
});

test('several embedded files are each a clause of their own, after the outer file\'s own part', () => {
  const inner = broken(pkg('docx', ['word/comments.xml', 'word/header1.xml']), 'word/document.xml', 'word/header1.xml');
  const outer = broken(pkg('docx', ['docProps/app.xml'], [[BOOK, workbook(['xl/workbook.xml'])], ['word/embeddings/Doc1.docx', inner]]), 'word/document.xml');
  const m = readOfficeMetadata(outer);
  assert.deepEqual(unreadable(m).map((x) => x.parts), [['word/document.xml'], [BOOK, 'word/embeddings/Doc1.docx']]);
  assert.equal(note(m), "metaset couldn't read the main text, so it can't tell whether that part names anyone. metaset keeps it unchanged in the new copy. If you change the names on the comments or tracked changes, metaset can't change them in that part, so any name in it stays. "
    + `metaset couldn't read parts of 2 embedded files, so it can't tell whether those parts name anyone: the part xl/workbook.xml of ${BOOK}; the main text and a header or footer of word/embeddings/Doc1.docx. Open the files in the app that made them to check.`);
  assert.equal(hiddenNotes(m.warnings, m.kind).filter((n) => n.type === 'unreadable-part').length, 1);
});

test('a document embedded two deep names the whole way to its broken part', () => {
  const deep = pkg('docx', [], [['word/embeddings/Inner.xlsx', workbook(['xl/sharedStrings.xml'])], ['word/embeddings/Props.xlsx', workbook(['docProps/core.xml'], { props: true })]]);
  const outer = pkg('docx', [], [['word/embeddings/Mid.docx', deep]]);
  const m = readOfficeMetadata(outer);
  const w = embedded(m)[0];
  assert.deepEqual(w.files, [{ file: 'word/embeddings/Mid.docx > word/embeddings/Inner.xlsx', parts: ['xl/sharedStrings.xml'], count: 1 }]);
  assert.deepEqual(w.propsFiles, [{ file: 'word/embeddings/Mid.docx > word/embeddings/Props.xlsx', parts: ['docProps/core.xml'], count: 1 }]);
  assert.match(note(m), /the part xl\/sharedStrings\.xml of the embedded file word\/embeddings\/Mid\.docx > word\/embeddings\/Inner\.xlsx, .* the document properties of the embedded file word\/embeddings\/Mid\.docx > word\/embeddings\/Props\.xlsx, so it can't show them\./);
  // The copy writes the deeper properties anew too; the broken worksheet part stays.
  const after = embedded(readOfficeMetadata(writeOfficeMetadata(outer.slice(), { title: 'T' }, {})));
  assert.deepEqual([after[0].files.map((f) => f.file), after[0].propsFileCount], [['word/embeddings/Mid.docx > word/embeddings/Inner.xlsx'], 0]);
});

test('500 embedded copies of a broken workbook give one short warning and note', () => {
  const book = workbook(SHEETS);
  const outer = pkg('docx', [], Array.from({ length: 500 }, (_, i) => [`word/embeddings/Microsoft_Excel_Worksheet${i}.xlsx`, book]));
  const m = readOfficeMetadata(outer);
  const w = unreadable(m);
  assert.equal(w.length, 1);
  assert.equal(w[0].fileCount, 500);
  assert.equal(w[0].files.length, 3);
  assert.ok(w[0].files.every((f) => f.parts.length === 3 && f.count === 5));
  assert.ok(JSON.stringify(w).length < 2000, `warning is ${JSON.stringify(w).length} bytes`);
  assert.ok(m.warnings.length < 10, `${m.warnings.length} warnings`);
  const text = note(m);
  assert.ok(text.length < 1000, `note is ${text.length} characters`);
  assert.match(text, /^metaset couldn't read parts of 500 embedded files, so it can't tell whether those parts name anyone: /);
  assert.match(text, /and 2 more parts of word\/embeddings\/Microsoft_Excel_Worksheet0\.xlsx; /);
  assert.match(text, /; and parts of 497 more files\. Open the files in the app that made them to check\.$/);
  assert.equal(text.match(/Microsoft_Excel_Worksheet/g).length, 3);
});

test('more than three files whose properties are written anew are counted, not all named', () => {
  const outer = pkg('docx', [], Array.from({ length: 5 }, (_, i) => [`word/embeddings/B${i}.xlsx`, workbook(['docProps/app.xml'], { props: true })]));
  const m = readOfficeMetadata(outer);
  assert.equal(note(m), "metaset couldn't read the document properties of 5 embedded files (word/embeddings/B0.xlsx, word/embeddings/B1.xlsx, word/embeddings/B2.xlsx and 2 more), so it can't show them. metaset writes them anew in the new copy, so none of the old values carry over.");
});

test('intact embedded documents add no note, and a copy still saves', () => {
  const m = readOfficeMetadata(pkg('docx', [], [[BOOK, workbook()]]));
  assert.deepEqual(unreadable(m), []);
  const bytes = pkg('docx', [], [[BOOK, workbook(['xl/workbook.xml'])]]);
  for (const opts of [{}, { removeAll: true }]) {
    const out = writeOfficeMetadata(bytes.slice(), { title: 'T' }, opts);
    assert.ok(entry(out, BOOK), 'the embedded workbook stays');
  }
});

const sheets = (n) => Array.from({ length: n }, (_, i) => `xl/worksheets/sheet${i + 1}.xml`);
const withSheets = (n, bad = n) => pkg('docx', [], [[BOOK, broken(pkg('xlsx', sheets(n)), ...sheets(bad))]]);

test('parts of one kind are counted as shown, and the rest are the parts not shown', () => {
  const m = readOfficeMetadata(withSheets(5));
  assert.deepEqual(embedded(m)[0].files, [{ file: BOOK, parts: sheets(3), count: 5 }]);
  assert.equal(note(m), `metaset couldn't read 3 worksheets and 2 more parts of the embedded file ${BOOK}, so it can't tell whether those parts name anyone. Open the file in the app that made it to check.`);
  // Other kinds keep their words, and nothing is left over to count.
  const bad = [...sheets(2), 'xl/comments1.xml'];
  const text = note(readOfficeMetadata(pkg('docx', [], [[BOOK, broken(pkg('xlsx', bad), ...bad)]])));
  assert.match(text, /^metaset couldn't read (?=.*2 worksheets)(?=.*the part xl\/comments1\.xml).* of the embedded file [^,]*, so it can't tell whether those parts name anyone\./);
  assert.doesNotMatch(text, /more part|a worksheet/);
});

test('the parts and "that part" or "those parts" agree in number', () => {
  assert.equal(note(readOfficeMetadata(withSheets(2))), `metaset couldn't read 2 worksheets of the embedded file ${BOOK}, so it can't tell whether those parts name anyone. Open the file in the app that made it to check.`);
  assert.equal(note(readOfficeMetadata(withSheets(2, 1))), `metaset couldn't read a worksheet of the embedded file ${BOOK}, so it can't tell whether that part names anyone. Open the file in the app that made it to check.`);
  // Two parts that read as one kind are still two parts.
  const props = readOfficeMetadata(pkg('docx', [], [[BOOK, workbook(['docProps/app.xml', 'xl/worksheets/sheet1.xml'])]]));
  assert.match(note(props), /^metaset couldn't read the document properties and a worksheet of the embedded file .*, so it can't tell whether those parts name anyone\./);
});

test('with keepEmbeddedMeta the properties are copied as they are, and the note says to check them', () => {
  const outer = pkg('docx', [], [[BOOK, workbook(['docProps/app.xml'], { props: true })]]);
  const m = readOfficeMetadata(outer);
  const kept = writeOfficeMetadata(outer.slice(), { title: 'T' }, { keepEmbeddedMeta: true });
  assert.deepEqual(entry(kept, BOOK).read(), entry(outer, BOOK).read());
  const generic = `metaset couldn't read the document properties of the embedded file ${BOOK}, so it can't tell whether that part names anyone. Open the file in the app that made it to check.`;
  assert.equal(hiddenNotes(m.warnings, m.kind, { keepEmbeddedMeta: true }).find((n) => n.type === 'unreadable-part').text, generic);
  // The page's options (none of the keep* ones) still get "anew", and it is.
  for (const opts of [{}, { removeAll: true }, { removeThumbnail: true }]) {
    assert.match(hiddenNotes(m.warnings, m.kind, opts).find((n) => n.type === 'unreadable-part').text, /metaset writes them anew in the new copy/);
    assert.notDeepEqual(entry(writeOfficeMetadata(outer.slice(), { title: 'T' }, opts), BOOK).read(), entry(outer, BOOK).read());
  }
  // Mixed with other broken files, those with properties join them.
  const both = readOfficeMetadata(pkg('docx', [], [[BOOK, workbook(['docProps/app.xml'], { props: true })], ['word/embeddings/B.xlsx', workbook(['xl/comments1.xml'])]]));
  assert.equal(hiddenNotes(both.warnings, both.kind, { keepEmbeddedMeta: true }).find((n) => n.type === 'unreadable-part').text,
    `metaset couldn't read parts of 2 embedded files, so it can't tell whether those parts name anyone: the part xl/comments1.xml of word/embeddings/B.xlsx; the document properties of ${BOOK}. Open the files in the app that made them to check.`);
});

test('a document cleaned only for what a keep option keeps is not said to get its properties anew under that option', () => {
  // Its only other metadata is the folder it was saved in.
  const main = '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"><mc:AlternateContent><mc:Choice Requires="x15"><x15ac:absPath url="C:/Users/jdoe/Documents/"/></mc:Choice></mc:AlternateContent></workbook>';
  const outer = pkg('docx', [], [[BOOK, broken(pkg('xlsx', ['docProps/app.xml'], [], { main }), 'docProps/app.xml')]]);
  const m = readOfficeMetadata(outer);
  assert.deepEqual(embedded(m)[0].propsKeep, ['keepSavedFolder']);
  assert.match(note(m), /metaset writes them anew in the new copy/);
  assert.deepEqual(unreadable(readOfficeMetadata(writeOfficeMetadata(outer.slice(), { title: 'T' }, {}))), []);
  const kept = writeOfficeMetadata(outer.slice(), { title: 'T' }, { keepSavedFolder: true });
  assert.deepEqual(entry(kept, BOOK).read(), entry(outer, BOOK).read());
  assert.match(hiddenNotes(m.warnings, m.kind, { keepSavedFolder: true }).find((n) => n.type === 'unreadable-part').text, /that part names anyone\. Open the file in the app that made it to check\.$/);
  // Another keep option leaves it cleaned.
  assert.match(hiddenNotes(m.warnings, m.kind, { keepPrinter: true }).find((n) => n.type === 'unreadable-part').text, /metaset writes them anew in the new copy/);
});

test('a very long embedded file or part name loses its middle in the note', () => {
  const name = `word/embeddings/${'x'.repeat(3000)}.xlsx`;
  const part = `xl/${'y'.repeat(500)}.xml`;
  const m = readOfficeMetadata(pkg('docx', [], [[name, broken(pkg('xlsx', [part]), part)]]));
  assert.deepEqual(embedded(m)[0].files[0].file, name);
  const n = hiddenNotes(m.warnings, m.kind).find((x) => x.type === 'unreadable-part');
  const shown = n.parts.filter((p) => typeof p !== 'string').map((p) => p.value);
  assert.equal(shown.length, 2);
  for (const [v, start, end] of [[shown[0], 'xl/yyy', 'yyy.xml'], [shown[1], 'word/embeddings/xxx', 'xxx.xlsx']]) {
    assert.equal([...v].length, 80);
    assert.ok(v.startsWith(start) && v.endsWith(end) && v.includes('…'), v);
  }
  assert.ok(n.text.length < 400, `note is ${n.text.length} characters`);
  // Names up to 80 characters are shown whole.
  const whole = `word/embeddings/${'z'.repeat(59)}.xlsx`;
  const w = readOfficeMetadata(pkg('docx', [], [[whole, workbook(['xl/comments1.xml'])]]));
  assert.ok(note(w).includes(whole));
});
