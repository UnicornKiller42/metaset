// The note on links to files on the author's computer says what each link
// becomes in the copy. Three things were off: with a folder that becomes
// "." and a PDF program's start folder, the aside "the folder the document
// is in" had no comma before "and leaves out"; a picture, a DDE topic, a
// database, an attached file's name or description, a PDF program and the
// workbook of a place in brackets name a file whatever they look like, but
// a last part with no extension (README, Makefile) was called a folder; and
// a DDE topic or such a workbook is shortened without a '#' part, as a file
// name may hold one, while the note took what follows '#' for a fragment.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readZip, writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';
import { readOdfMetadata, writeOdfMetadata } from '../src/odf.js';
import { readOfficeMetadata, writeOfficeMetadata } from '../src/office.js';
import { readMetadata } from '../src/pdf.js';
import { removeAllDoes, shortKind } from '../src/local-paths.js';
import { makePdf, pages } from './helpers.js';

const hidden = async (name, bytes, type = 'local-file-links') => (await openFile(name, bytes)).hidden.find((n) => n.type === type)?.text;
const part = (bytes, name) => new TextDecoder().decode(readZip(bytes).entries.find((e) => e.name === name).read());

test('a comma closes the "." aside before "and leaves out"', () => {
  for (const n of [1, 2]) {
    const it = n === 1 ? 'it' : 'them';
    for (const starts of [1, 2]) {
      const out = starts === 1 ? 'leaves out the folder a linked program starts in' : 'leaves out the folders linked programs start in';
      for (const q of [undefined, ['“', '”']]) {
        const dot = q ? '“.”' : '"."';
        assert.equal(removeAllDoes(n, ['dot'], starts, q), `shortens ${it} to ${dot}, the folder the document is in, and ${out}`);
        assert.equal(removeAllDoes(n, ['dot', 'file'], starts, q), `shortens ${it} to the file name or to ${dot}, the folder the document is in, and ${out}`);
        assert.equal(removeAllDoes(n, ['dot', 'folder'], starts, q), `shortens ${it} to the folder name or to ${dot}, the folder the document is in, and ${out}`);
        assert.equal(removeAllDoes(n, ['dot', 'file', 'folder'], starts, q), `shortens ${it} to the file or folder name or to ${dot}, the folder the document is in, and ${out}`);
        assert.equal(removeAllDoes(n, ['file'], starts, q), `shortens ${it} to the file name and ${out}`);
        assert.equal(removeAllDoes(n, ['folder'], starts, q), `shortens ${it} to the folder name and ${out}`);
        assert.equal(removeAllDoes(n, ['file', 'folder'], starts, q), `shortens ${it} to the file or folder name and ${out}`);
        assert.equal(removeAllDoes(n, [], starts, q), out);
      }
      assert.equal(removeAllDoes(n, ['dot'], 0), `shortens ${it} to ".", the folder the document is in`);
    }
  }
});

function pdf(objects, annot) {
  const ps = pages(['Links']).map(([n, b]) => (n === 3 && annot ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R]')] : [n, b]));
  return makePdf([{ objects: [...objects, ...ps], trailer: '/Root 1 0 R' }]);
}
const pdfNote = (bytes) => readMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

test('a PDF note with "." and a start folder has its comma', async () => {
  const bytes = pdf([
    [1, '<< /Type /Catalog /Pages 2 0 R >>'],
    [10, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /Win << /F (notepad.exe) /D (C:\\\\Users\\\\jdoe\\\\Documents) /P (C:\\\\Users\\\\jdoe\\\\) >> >> >>'],
  ], true);
  const w = pdfNote(bytes);
  assert.deepEqual(w.shortTo, ['dot']);
  assert.match(w.message, /"Remove everything" shortens it to "\.", the folder the document is in, and leaves out the folder a linked program starts in\.$/);
  assert.match(await hidden('a.pdf', bytes), /“Remove everything” shortens it to “\.”, the folder the document is in, and leaves out the folder a linked program starts in\.$/);
});

test('what always names a file is never called a folder', () => {
  assert.equal(shortKind('C:\\Users\\jdoe\\README', false), 'folder');
  assert.equal(shortKind('C:\\Users\\jdoe\\README', false, true), 'file');
  assert.equal(shortKind('C:\\Users\\jdoe\\', false, true), 'dot');
  assert.equal(shortKind('/Users/janesvg', false, true), 'dot');
});

test('a PDF attached file or description with no extension shortens to the file name', async () => {
  const bytes = pdf([
    [1, '<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(README) 20 0 R] >> >> >>'],
    [20, '<< /Type /Filespec /F (C:\\\\Users\\\\jdoe\\\\README) /UF (README) /Desc (/Users/qmarlowe/Makefile) /EF << /F 21 0 R >> >>'],
    [21, '<< /Type /EmbeddedFile /Length 2 >>\nstream\nab\nendstream'],
  ]);
  const w = pdfNote(bytes);
  assert.deepEqual(w.shortTo, ['file']);
  assert.match(w.message, /"Remove everything" shortens them to the file name\.$/);
  assert.match(await hidden('a.pdf', bytes), /“Remove everything” shortens them to the file name\.$/);
});

test('a PDF program with no extension is a file', () => {
  const bytes = pdf([
    [1, '<< /Type /Catalog /Pages 2 0 R >>'],
    [10, '<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A << /S /Launch /Win << /F (C:\\\\Users\\\\jdoe\\\\tools\\\\run) >> >> >>'],
  ], true);
  const w = pdfNote(bytes);
  assert.deepEqual(w.shortTo, ['file']);
  assert.deepEqual(w.pointTo, ['file']);
  assert.match(w.message, /^1 link points to a file on .*shortens it to the file name\.$/);
});

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODT = 'application/vnd.oasis.opendocument.text';
const odt = (body) => writeZip([
  { name: 'mimetype', data: ODT, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:text>${body}</office:text></office:body></office:document-content>` },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODT}"/>\n</manifest:manifest>` },
]);
const odfNote = (bytes) => readOdfMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');
const image = (href) => `<text:p><draw:frame><draw:image xlink:type="simple" xlink:href="${href}"/></draw:frame></text:p>`;
const topic = (t) => `<text:dde-connection-decls><text:dde-connection-decl office:name="P" office:dde-application="soffice" office:dde-topic="${t}" office:dde-item="Sheet1.A1"/></text:dde-connection-decls>`;
const database = (t) => `<text:p><text:database-display text:database-name="${t}" text:table-name="T" text:column-name="C">x</text:database-display></text:p>`;

test('an ODT picture with no extension shortens to the file name', async () => {
  const bytes = odt(image('/Users/janesvg/Desktop/Makefile'));
  assert.match(part(writeOdfMetadata(bytes, {}, { removeAll: true }), 'content.xml'), /xlink:href="Makefile"/);
  const w = odfNote(bytes);
  assert.deepEqual(w.shortTo, ['file']);
  assert.match(w.message, /^1 picture keeps the path .*"Remove everything" shortens it to the file name\.$/);
  assert.match(await hidden('a.odt', bytes), /“Remove everything” shortens it to the file name\.$/);
  // A picture whose path becomes "." still says so.
  assert.deepEqual(odfNote(odt(image('C:/Users/jdoe/'))).shortTo, ['dot']);
});

test('an ODF DDE topic or database with no extension is a file', () => {
  for (const body of [topic('C:/Users/jdoe/Prices'), database('/Users/qmarlowe/Addresses')]) {
    const w = odfNote(odt(body));
    assert.deepEqual(w.shortTo, ['file']);
    assert.deepEqual(w.pointTo, ['file']);
    assert.match(w.message, /^1 link points to a file on .*shortens it to the file name\.$/);
  }
});

test('the note on an ODF DDE topic names what the copy gets', async () => {
  const bytes = odt(topic('C:/Users/jdoe/#Prices.ods'));
  assert.match(part(writeOdfMetadata(bytes, {}, { removeAll: true }), 'content.xml'), /office:dde-topic="#Prices\.ods"/);
  const w = odfNote(bytes);
  assert.deepEqual(w.shortTo, ['file']);
  assert.deepEqual(w.pointTo, ['file']);
  assert.match(w.message, /^1 link points to a file on .*"Remove everything" shortens it to the file name\.$/);
  assert.match(await hidden('a.odt', bytes), /^A link in this document points to a file .*“Remove everything” shortens it to the file name\.$/);
  // The same in a database name and a DDE formula; a HYPERLINK keeps its '#' part.
  assert.deepEqual(odfNote(odt(database('/Users/qmarlowe/#Contacts.odb'))).shortTo, ['file']);
  const formula = (f) => `<table:table><table:table-row><table:table-cell table:formula="${f}"/></table:table-row></table:table>`;
  const dde = odt(formula('of:=DDE(&quot;soffice&quot;;&quot;C:/Users/jdoe/#Q4.ods&quot;;&quot;Sheet1.A1&quot;)'));
  assert.match(part(writeOdfMetadata(dde, {}, { removeAll: true }), 'content.xml'), /&quot;#Q4\.ods&quot;/);
  assert.deepEqual(odfNote(dde).shortTo, ['file']);
  const link = odt(formula('of:=HYPERLINK(&quot;C:/Users/jdoe/#Q4.ods&quot;)'));
  assert.match(part(writeOdfMetadata(link, {}, { removeAll: true }), 'content.xml'), /HYPERLINK\(&quot;\.#Q4\.ods&quot;\)/);
  assert.deepEqual(odfNote(link).shortTo, ['dot']);
});

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rels = (list) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const book = (sheet, ddeTopic) => writeZip([
  ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    + '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>'],
  ['_rels/.rels', rels([['rId1', 'officeDocument', 'xl/workbook.xml']])],
  ['xl/workbook.xml', `${XML}<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>${ddeTopic ? '<externalReferences><externalReference r:id="rId2"/></externalReferences>' : ''}</workbook>`],
  ['xl/_rels/workbook.xml.rels', rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ...(ddeTopic ? [['rId2', 'externalLink', 'externalLinks/externalLink1.xml']] : [])])],
  ['xl/worksheets/sheet1.xml', `${XML}<worksheet xmlns="${S}"><sheetData><row r="1"><c r="A1" t="str">${sheet}</c></row></sheetData></worksheet>`],
  ...(ddeTopic ? [['xl/externalLinks/externalLink1.xml', `${XML}<externalLink xmlns="${S}"><ddeLink ddeService="WINWORD" ddeTopic="${ddeTopic}"><ddeItems><ddeItem name="OLE_LINK1"/></ddeItems></ddeLink></externalLink>`]] : []),
].map(([name, data]) => ({ name, data, method: 8 })));
const officeNote = (bytes) => readOfficeMetadata(bytes).warnings.find((w) => w.type === 'local-file-links');

test('an Excel DDE topic names what the copy gets', () => {
  for (const [t, copy] of [['C:\\Users\\jdoe\\#Report.docx', '#Report.docx'], ['C:\\Users\\jdoe\\Report', 'Report']]) {
    const bytes = book('', t);
    assert.match(part(writeOfficeMetadata(bytes, {}, { removeAll: true }), 'xl/externalLinks/externalLink1.xml'), new RegExp(`ddeTopic="${copy}"`));
    const w = officeNote(bytes);
    assert.deepEqual(w.shortTo, ['file']);
    assert.deepEqual(w.pointTo, ['file']);
    assert.match(w.message, /^1 link points to a file on .*shortens it to the file name\.$/);
  }
});

test('the workbook of a place in brackets names what the copy gets', () => {
  const bytes = book('<f>HYPERLINK("[C:\\Users\\jdoe\\#Book.xlsx]Sheet1!A1","Go")</f>');
  assert.match(part(writeOfficeMetadata(bytes, {}, { removeAll: true }), 'xl/worksheets/sheet1.xml'), /HYPERLINK\("\[#Book\.xlsx\]Sheet1!A1"/);
  const w = officeNote(bytes);
  assert.deepEqual(w.shortTo, ['file']);
  assert.deepEqual(w.pointTo, ['file']);
  // A whole address keeps its '#' part, as before.
  const whole = book('<f>HYPERLINK("C:\\Users\\jdoe\\#Book.xlsx","Go")</f>');
  assert.match(part(writeOfficeMetadata(whole, {}, { removeAll: true }), 'xl/worksheets/sheet1.xml'), /HYPERLINK\("\.#Book\.xlsx"/);
  assert.deepEqual(officeNote(whole).shortTo, ['dot']);
});

test('a Word picture with no extension shortens to the file name', () => {
  const docx = writeZip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', rels([['rId1', 'officeDocument', 'word/document.xml']])],
    ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body><w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1" descr="C:\\Users\\jdoe\\Desktop\\scan"/></wp:inline></w:drawing></w:r></w:p></w:body></w:document>`],
  ].map(([name, data]) => ({ name, data, method: 8 })));
  assert.match(part(writeOfficeMetadata(docx, {}, { removeAll: true }), 'word/document.xml'), /descr="scan"/);
  const w = officeNote(docx);
  assert.deepEqual(w.shortTo, ['file']);
  assert.match(w.message, /^1 picture keeps the path .*shortens it to the file name\.$/);
});
