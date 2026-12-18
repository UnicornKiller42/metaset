// A Word field that links to a file keeps the path in its field code, as
// text in the document body, a header or a footnote: INCLUDEPICTURE and
// INCLUDETEXT, LINK (a range pasted from Excel with Paste Link), HYPERLINK
// to a local file, DDE / DDEAUTO, IMPORT and RD. Word doubles every
// backslash in a field code ("C:\\Users\\jane.doe\\..."), and often splits
// one code over several w:instrText runs. The path names the folder the
// file was in, and so the author's account. metaset reports these paths
// with the other local links, and "remove everything" shortens them to the
// file name, as it does for the relationships.

import { test, describe } from 'node:test';
import assert from 'node:assert/strict';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readZip, writeZip } from '../src/zip.js';
import { openFile, hiddenGone } from '../src/ui-formats.js';

const T = { time: 0x6000, date: 0x5a21 };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const PIC = 'C:\\Users\\jane.doe\\Pictures\\Logos\\logo & seal.png';
const BOOK = 'C:\\Users\\jane.doe\\Documents\\Finance\\Budget 2026.xlsx';
const TEXT = '/Users/jane.doe/Documents/Boilerplate/footer.docx';

const zip = (parts) => writeZip(parts.map(([name, data]) => ({ name, data, method: 8, ...T })));
const text = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());
const allText = (bytes) => readZip(bytes).entries.map((e) => new TextDecoder().decode(e.read())).join('\n');
const byType = (ws) => Object.fromEntries(ws.map((w) => [w.type, w]));
const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
// A path as Word writes it in a field code: every backslash doubled.
const code = (p) => esc(p.replace(/\\/g, '\\\\'));

const CT = `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
  + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
  + '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>';
const PKG_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
const DOC_RELS = `${XML}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/header" Target="header1.xml"/></Relationships>`;

const run = (inner) => `<w:r>${inner}</w:r>`;
const fld = (type) => run(`<w:fldChar w:fldCharType="${type}"/>`);
const instr = (s) => run(`<w:instrText xml:space="preserve">${s}</w:instrText>`);
// A complex field, its code split over the given runs.
const field = (pieces, result = 'x') => fld('begin') + pieces.map(instr).join('') + fld('separate') + run(`<w:t>${result}</w:t>`) + fld('end');

// The body: a linked picture with its code split in three runs (as Word
// often writes it), an Excel range pasted with Paste Link, a web link and a
// page number. Only the first two name local files.
const body = (pic, book) => `<w:p>${field([' INCLUDEPICTURE  "', code(pic).slice(0, 12), `${code(pic).slice(12)}" \\d `])}</w:p>`
  + `<w:p>${field([` LINK Excel.Sheet.12 "${code(book)}" "Sheet1!R1C1:R4C3" \\a \\f 4 \\h `])}</w:p>`
  + `<w:p>${field([' HYPERLINK "https://example.com/Users/report" '])}${field([' PAGE '], '1')}</w:p>`;
const header = (inc) => `${XML}<w:hdr ${W}><w:p><w:fldSimple w:instr=" INCLUDETEXT &quot;${code(inc)}&quot; \\* MERGEFORMAT "><w:r><w:t>Footer text</w:t></w:r></w:fldSimple></w:p></w:hdr>`;
const document = (inner) => `${XML}<w:document ${W}><w:body>${inner}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>`;

const docx = (pic = PIC, book = BOOK, inc = TEXT) => zip([
  ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
  ['word/document.xml', document(body(pic, book))],
  ['word/_rels/document.xml.rels', DOC_RELS],
  ['word/header1.xml', header(inc)],
]);

describe('Word field codes that link to files', () => {
  test('readOfficeMetadata reports the paths in field codes with the other local links', () => {
    const links = byType(readOfficeMetadata(docx()).warnings)['local-file-links'];
    assert.ok(links, 'the paths are reported');
    assert.equal(links.count, 3, 'the picture, the Excel range and the included text');
    assert.deepEqual(links.targets, [TEXT, PIC, BOOK].sort());
    assert.deepEqual(links.parts, ['word/document.xml', 'word/header1.xml']);
  });

  test('web links, page numbers and other fields are not reported', () => {
    const plain = zip([
      ['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS],
      ['word/document.xml', document(`<w:p>${field([' HYPERLINK "https://example.com/Users/report" '])}${field([' PAGE '], '1')}${field([' REF _Ref1 \\h '])}</w:p>`)],
      ['word/_rels/document.xml.rels', DOC_RELS],
      ['word/header1.xml', `${XML}<w:hdr ${W}><w:p><w:fldSimple w:instr=" FILENAME \\p "><w:r><w:t>a.docx</w:t></w:r></w:fldSimple></w:p></w:hdr>`],
    ]);
    assert.equal(byType(readOfficeMetadata(plain).warnings)['local-file-links'], undefined);
  });

  test('remove everything shortens them to the file name and keeps the rest of each field', () => {
    const out = writeOfficeMetadata(docx(), {}, { removeAll: true });
    for (const v of ['jane.doe', 'Logos', 'Finance', 'Boilerplate', 'Users\\\\']) assert.ok(!allText(out).includes(v), v);
    // A split code is put together in its first run; the other runs stay, empty.
    const doc = text(out, 'word/document.xml');
    assert.ok(doc.includes(`<w:instrText xml:space="preserve"> INCLUDEPICTURE  "logo &amp; seal.png" \\d </w:instrText></w:r><w:r><w:instrText xml:space="preserve"></w:instrText></w:r><w:r><w:instrText xml:space="preserve"></w:instrText>`), doc);
    assert.ok(doc.includes(field([' LINK Excel.Sheet.12 "Budget 2026.xlsx" "Sheet1!R1C1:R4C3" \\a \\f 4 \\h '])));
    assert.ok(doc.includes(`<w:p>${field([' HYPERLINK "https://example.com/Users/report" '])}${field([' PAGE '], '1')}</w:p>`), 'other fields stay as they are');
    assert.equal(text(out, 'word/header1.xml'), header('footer.docx'));
    assert.equal(byType(readOfficeMetadata(out).warnings)['local-file-links'], undefined);
    const again = writeOfficeMetadata(out, {}, { removeAll: true });
    assert.equal(text(again, 'word/document.xml'), doc, 'a second save has nothing left to do');
  });

  test('a network share, a file: URL and a path without quotes', () => {
    for (const [pieces, short] of [
      [[' INCLUDEPICTURE "\\\\\\\\fileserver\\\\home\\\\jdoe\\\\logo.png" \\d '], ' INCLUDEPICTURE "logo.png" \\d '],
      [[' HYPERLINK "file:///C:\\\\Users\\\\jane.doe\\\\Documents\\\\Notes.docx" '], ' HYPERLINK "Notes.docx" '],
      [[' INCLUDETEXT C:\\\\Users\\\\jane.doe\\\\Documents\\\\part.docx '], ' INCLUDETEXT part.docx '],
    ]) {
      const input = zip([['[Content_Types].xml', CT], ['_rels/.rels', PKG_RELS], ['word/document.xml', document(`<w:p>${field(pieces)}</w:p>`)]]);
      assert.equal(byType(readOfficeMetadata(input).warnings)['local-file-links']?.count, 1, pieces[0]);
      const out = writeOfficeMetadata(input, {}, { removeAll: true });
      assert.equal(text(out, 'word/document.xml'), document(`<w:p>${field([short])}</w:p>`), pieces[0]);
    }
  });

  test('a plain save keeps the field codes as they are', () => {
    const input = docx();
    const out = writeOfficeMetadata(input, { core: { title: 'Report' } }, {});
    assert.equal(text(out, 'word/document.xml'), text(input, 'word/document.xml'));
    assert.equal(text(out, 'word/header1.xml'), text(input, 'word/header1.xml'));
  });

  test('the note in the app, and what the save removed', async () => {
    const doc = await openFile('report.docx', docx());
    const note = doc.hidden.find((n) => n.type === 'local-file-links');
    assert.match(note.text, /^3 links in this document point to files on the computer it was made on/);
    const after = await openFile('report.docx', writeOfficeMetadata(docx(), {}, { removeAll: true }));
    assert.deepEqual(hiddenGone(doc.hidden, after.hidden), ['links to files on this computer']);
  });
});
