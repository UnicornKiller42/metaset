// A macro-enabled Office file (.docm, .xlsm, .pptm) keeps its VBA project in
// vbaProject.bin: the code and its comments, which can name whoever wrote
// them, and the folders of the files and templates it refers to. metaset
// keeps it as it is and, as for the macros of an OpenDocument file, says so
// in a note; files without macros get no such note.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
// Not a real VBA project: metaset only notes the part and copies it.
const VBA = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3, 4]);

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data: typeof data === 'string' ? new TextEncoder().encode(data) : data, method: 8 })));

const docm = ({ macros = true } = {}) => zip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>`
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.document.macroEnabled.main+xml"/></Types>'],
  ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`],
  ['word/document.xml', `${XML}<w:document ${W}><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`],
  ['word/_rels/document.xml.rels', `${XML}<Relationships xmlns="${PR}">${macros ? `<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>` : ''}</Relationships>`],
  ...(macros ? [['word/vbaProject.bin', VBA]] : []),
]);

test('a VBA project gets a note that names its part', () => {
  const w = readOfficeMetadata(docm()).warnings.find((x) => x.type === 'macros');
  assert.ok(w, 'a macros note');
  assert.deepEqual(w.parts, ['word/vbaProject.bin']);
});

test('a file without macros gets no such note', () => {
  assert.equal(readOfficeMetadata(docm({ macros: false })).warnings.find((x) => x.type === 'macros'), undefined);
});

test('the page says the macros stay', async () => {
  const doc = await openFile('a.docm', docm());
  const n = doc.hidden.find((x) => x.type === 'macros');
  assert.ok(n, 'a macros note on the page');
  assert.match(n.text, /keeps them/);
  assert.match(n.text, /VBA/);
});

test('the copy keeps the VBA project byte for byte, also with Remove everything', () => {
  for (const opts of [{}, { removeAll: true }]) {
    const out = writeOfficeMetadata(docm(), { title: 'x' }, opts);
    const e = readZip(out).entries.find((x) => x.name === 'word/vbaProject.bin');
    assert.ok(e, 'still there');
    assert.deepEqual([...e.read()], [...VBA]);
  }
});

// The same note for a workbook, a presentation, a part named in capitals,
// a VBA project that the main part's relationship or [Content_Types].xml
// names at another place, and Excel 4.0 macro sheets.
const VBA_REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject';
const MAIN = {
  word: ['word/document.xml', 'application/vnd.ms-word.document.macroEnabled.main+xml', `<w:document ${W}><w:body><w:p/></w:body></w:document>`],
  xl: ['xl/workbook.xml', 'application/vnd.ms-excel.sheet.macroEnabled.main+xml', `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}"><sheets/></workbook>`],
  ppt: ['ppt/presentation.xml', 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml', '<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'],
};
const pkg = (folder, { rels = '', overrides = '', parts = [] } = {}) => {
  const [main, type, body] = MAIN[folder];
  const slash = main.lastIndexOf('/');
  return zip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/${main}" ContentType="${type}"/>${overrides}</Types>`],
    ['_rels/.rels', `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="${main}"/></Relationships>`],
    [main, `${XML}${body}`],
    [`${main.slice(0, slash)}/_rels/${main.slice(slash + 1)}.rels`, `${XML}<Relationships xmlns="${PR}">${rels}</Relationships>`],
    ...parts,
  ]);
};
const vbaRel = (target, type = VBA_REL) => `<Relationship Id="rId9" Type="${type}" Target="${target}"/>`;
const macroParts = (bytes) => readOfficeMetadata(bytes).warnings.filter((x) => x.type === 'macros').map((x) => x.parts);
const SHEET = `${XML}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"/>`;
const MS_REL = 'http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet';
const INTL_REL = 'http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet';

test('a workbook and a presentation with a VBA project get the note', () => {
  assert.deepEqual(macroParts(pkg('xl', { rels: vbaRel('vbaProject.bin'), parts: [['xl/vbaProject.bin', VBA]] })), [['xl/vbaProject.bin']]);
  assert.deepEqual(macroParts(pkg('ppt', { rels: vbaRel('vbaProject.bin'), parts: [['ppt/vbaProject.bin', VBA]] })), [['ppt/vbaProject.bin']]);
});

test('a VBA project named in capitals gets the note', () => {
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('VBAPROJECT.BIN'), parts: [['WORD/VBAPROJECT.BIN', VBA]] })), [['WORD/VBAPROJECT.BIN']]);
});

test('a VBA project at another name or folder is found by its relationship', () => {
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('macros1.bin'), parts: [['word/macros1.bin', VBA]] })), [['word/macros1.bin']]);
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('vba/vbaProject.bin'), parts: [['word/vba/vbaProject.bin', VBA]] })), [['word/vba/vbaProject.bin']]);
  assert.deepEqual(macroParts(pkg('ppt', { rels: vbaRel('/ppt/x/Code.bin'), parts: [['ppt/x/Code.bin', VBA]] })), [['ppt/x/Code.bin']]);
});

test('a VBA project at another name is found by its content type', () => {
  const overrides = '<Override PartName="/xl/code/project.dat" ContentType="application/vnd.ms-office.vbaProject"/>';
  assert.deepEqual(macroParts(pkg('xl', { overrides, parts: [['xl/code/project.dat', VBA]] })), [['xl/code/project.dat']]);
});

test('a VBA project that the name, the relationship and the content type all point to is listed once', () => {
  const overrides = '<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>';
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('vbaProject.bin'), overrides, parts: [['word/vbaProject.bin', VBA]] })), [['word/vbaProject.bin']]);
});

test('other .bin parts and a relationship to a missing part give no note', () => {
  const parts = [['word/embeddings/oleObject1.bin', VBA], ['word/printerSettings/printerSettings1.bin', new Uint8Array(4)]];
  assert.deepEqual(macroParts(pkg('word', { parts })), []);
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('gone.bin') })), []);
});

test('Excel 4.0 macro sheets get the same note, found by folder, relationship or content type', () => {
  // In xl/macrosheets/, with its relationship and content type.
  const plain = pkg('xl', {
    rels: vbaRel('macrosheets/sheet1.xml', MS_REL),
    overrides: '<Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"/>',
    parts: [['xl/macrosheets/sheet1.xml', SHEET]],
  });
  assert.deepEqual(macroParts(plain), [['xl/macrosheets/sheet1.xml']]);
  // An international macro sheet elsewhere, by its relationship only.
  assert.deepEqual(macroParts(pkg('xl', { rels: vbaRel('worksheets/m1.xml', INTL_REL), parts: [['xl/worksheets/m1.xml', SHEET]] })), [['xl/worksheets/m1.xml']]);
  // One by its content type only.
  const overrides = '<Override PartName="/xl/other/m2.xml" ContentType="application/vnd.ms-excel.intlmacrosheet+xml"/>';
  assert.deepEqual(macroParts(pkg('xl', { overrides, parts: [['xl/other/m2.xml', SHEET]] })), [['xl/other/m2.xml']]);
});

test('a workbook with a VBA project and a macro sheet gets one note naming both', () => {
  const book = pkg('xl', {
    rels: vbaRel('vbaProject.bin') + vbaRel('macrosheets/sheet1.xml', MS_REL).replace('rId9', 'rId8'),
    parts: [['xl/vbaProject.bin', VBA], ['xl/macrosheets/sheet1.xml', SHEET]],
  });
  assert.deepEqual(macroParts(book), [['xl/vbaProject.bin', 'xl/macrosheets/sheet1.xml']]);
});

test('the page names the macro parts and says what kind of macros they are', async () => {
  const vba = (await openFile('a.xlsm', pkg('xl', { rels: vbaRel('vbaProject.bin'), parts: [['xl/vbaProject.bin', VBA]] }))).hidden.find((x) => x.type === 'macros');
  assert.match(vba.text, /macros \(VBA\)/);
  assert.match(vba.text, /xl\/vbaProject\.bin/);
  assert.doesNotMatch(vba.text, /Excel 4\.0/);
  const sheet = (await openFile('a.xlsm', pkg('xl', { parts: [['xl/macrosheets/sheet1.xml', SHEET]] }))).hidden.find((x) => x.type === 'macros');
  assert.match(sheet.text, /macros \(an Excel 4\.0 macro sheet\)/);
  assert.doesNotMatch(sheet.text, /VBA/);
  assert.match(sheet.text, /xl\/macrosheets\/sheet1\.xml/);
  assert.match(sheet.text, /keeps them as they are, except that Remove everything shortens the paths of links to local files in the macro sheet, as in other sheets/);
  assert.doesNotMatch(vba.text, /except/);
  const pres = (await openFile('a.pptm', pkg('ppt', { rels: vbaRel('vbaProject.bin'), parts: [['ppt/vbaProject.bin', VBA]] }))).hidden.find((x) => x.type === 'macros');
  assert.ok(pres, 'a macros note for a presentation');
});

test('the copy keeps renamed VBA projects and macro sheets byte for byte', () => {
  const src = pkg('xl', { rels: vbaRel('code/x.bin'), parts: [['xl/code/x.bin', VBA], ['xl/macrosheets/sheet1.xml', SHEET]] });
  for (const opts of [{}, { removeAll: true }]) {
    const out = readZip(writeOfficeMetadata(src, { title: 'x' }, opts)).entries;
    assert.deepEqual([...out.find((x) => x.name === 'xl/code/x.bin').read()], [...VBA]);
    assert.equal(new TextDecoder().decode(out.find((x) => x.name === 'xl/macrosheets/sheet1.xml').read()), SHEET);
  }
});

test('a target with ../ and %20, backslashes, a #fragment or a ?query still names the part', () => {
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('../word/my%20code.bin'), parts: [['word/my code.bin', VBA]] })), [['word/my code.bin']]);
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('\\word\\code\\x.bin'), parts: [['word/code/x.bin', VBA]] })), [['word/code/x.bin']]);
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('macros1.bin#part'), parts: [['word/macros1.bin', VBA]] })), [['word/macros1.bin']]);
  assert.deepEqual(macroParts(pkg('word', { rels: vbaRel('macros1.bin?v=2'), parts: [['word/macros1.bin', VBA]] })), [['word/macros1.bin']]);
});

test('an Override PartName that is absolute and percent-escaped names the part', () => {
  const overrides = '<Override PartName="/xl/My%20Code/project%231.dat" ContentType="application/vnd.ms-office.vbaProject"/>';
  assert.deepEqual(macroParts(pkg('xl', { overrides, parts: [['xl/My Code/project#1.dat', VBA]] })), [['xl/My Code/project#1.dat']]);
});

test('a macro relationship with TargetMode External names no part', () => {
  const rels = `<Relationship Id="rId9" Type="${VBA_REL}" Target="macros1.bin" TargetMode="External"/>`;
  assert.deepEqual(macroParts(pkg('word', { rels, parts: [['word/macros1.bin', VBA]] })), []);
});

test('the page names three parts and counts the rest, and says sheets for more than one', async () => {
  const sheets = [1, 2, 3, 4, 5].map((i) => [`xl/macrosheets/sheet${i}.xml`, SHEET]);
  const n = (await openFile('a.xlsm', pkg('xl', { parts: sheets }))).hidden.find((x) => x.type === 'macros');
  assert.match(n.text, /macros \(Excel 4\.0 macro sheets\) in xl\/macrosheets\/sheet1\.xml, xl\/macrosheets\/sheet2\.xml, xl\/macrosheets\/sheet3\.xml and 2 more parts,/);
  assert.match(n.text, /in the macro sheets, as in other sheets/);
  const four = (await openFile('a.xlsm', pkg('xl', { rels: vbaRel('vbaProject.bin'), parts: [['xl/vbaProject.bin', VBA], ...sheets.slice(0, 3)] }))).hidden.find((x) => x.type === 'macros');
  assert.match(four.text, /macros \(VBA and Excel 4\.0 macro sheets\) in .* and one more part,/);
});

test('Remove everything shortens a local HYPERLINK path in a macro sheet; otherwise the sheet stays as it is', () => {
  const sheet = `${XML}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>HYPERLINK("C:\\Users\\jdoe\\Documents\\Report.docx","Report")</f></c></row></sheetData></xm:macrosheet>`;
  const src = pkg('xl', { rels: vbaRel('macrosheets/sheet1.xml', MS_REL), parts: [['xl/macrosheets/sheet1.xml', sheet]] });
  const after = (opts) => new TextDecoder().decode(readZip(writeOfficeMetadata(src, { title: 'x' }, opts)).entries.find((x) => x.name === 'xl/macrosheets/sheet1.xml').read());
  assert.equal(after({}), sheet);
  assert.equal(after({ removeAll: true }), sheet.replace('C:\\Users\\jdoe\\Documents\\Report.docx', 'Report.docx'));
});

// Remove everything shortens HYPERLINK paths only in the sheets it rewrites
// (xl/worksheets/, xl/macrosheets/ and xl/dialogsheets/, not their
// subfolders), so a macro sheet found elsewhere by its relationship or
// content type gets no such promise.
test('the note promises shortened paths only for the macro sheets Remove everything rewrites', async () => {
  const F = 'HYPERLINK("C:\\Users\\jdoe\\Documents\\Report.docx","R")';
  const sheet = `${XML}<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>${F}</f></c></row></sheetData></xm:macrosheet>`;
  const one = (name) => pkg('xl', { overrides: `<Override PartName="/${name}" ContentType="application/vnd.ms-excel.macrosheet+xml"/>`, parts: [[name, sheet]] });
  const kept = (src, name) => new TextDecoder().decode(readZip(writeOfficeMetadata(src, { title: 'x' }, { removeAll: true })).entries.find((x) => x.name === name).read()).includes(F);
  for (const name of ['xl/other/m2.xml', 'xl/macrosheets/sub/m3.xml']) {
    const src = one(name);
    assert.equal(kept(src, name), true, `${name} keeps its path`);
    const w = readOfficeMetadata(src).warnings.find((x) => x.type === 'macros');
    assert.deepEqual(w.sheets, [name]);
    assert.doesNotMatch(w.message, /except/);
    const n = (await openFile('a.xlsm', src)).hidden.find((x) => x.type === 'macros');
    assert.match(n.text, /macros \(an Excel 4\.0 macro sheet\)/);
    assert.match(n.text, /metaset keeps them as they are; remove them/);
    assert.doesNotMatch(n.text, /shortens/);
  }
  for (const name of ['xl/macrosheets/sheet1.xml', 'xl/worksheets/m1.xml']) {
    const src = one(name);
    assert.equal(kept(src, name), false, `${name} is shortened`);
    assert.match((await openFile('a.xlsm', src)).hidden.find((x) => x.type === 'macros').text, /shortens the paths of links to local files in the macro sheet, as in other sheets/);
  }
  // One of each: the note names the sheet whose paths it shortens.
  const both = pkg('xl', {
    overrides: '<Override PartName="/xl/other/m2.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"/>',
    parts: [['xl/macrosheets/sheet1.xml', sheet], ['xl/other/m2.xml', sheet]],
  });
  assert.equal(kept(both, 'xl/other/m2.xml'), true);
  assert.equal(kept(both, 'xl/macrosheets/sheet1.xml'), false);
  const w = readOfficeMetadata(both).warnings.find((x) => x.type === 'macros');
  assert.deepEqual(w.shortened, ['xl/macrosheets/sheet1.xml']);
  assert.match(w.message, /except that Remove everything shortens the paths of links to local files in xl\/macrosheets\/sheet1\.xml, as in other sheets/);
  const n = (await openFile('a.xlsm', both)).hidden.find((x) => x.type === 'macros');
  assert.match(n.text, /shortens the paths of links to local files in xl\/macrosheets\/sheet1\.xml, as in other sheets/);
  assert.doesNotMatch(n.text, /in the macro sheets/);
});
