// A link to a folder that "Remove everything" shortens to "." (one that
// ends in a separator, or a home folder alone) has no file name, yet the
// note on local links said it was shortened "to the file name". The note
// now says what each link becomes: "to the file name" for files, as
// before, "to "."" for a folder that becomes ".", and "to the folder name"
// for a folder that keeps its last part (\\server\clients\jdoe), taken as
// a folder because that part has no extension. Links of more than one kind
// get words that are true of each of them.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';
import { readOdfMetadata } from '../src/odf.js';
import { readOfficeMetadata } from '../src/office.js';
import { shortKind, shortenedTo } from '../src/local-paths.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
  + 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODT = 'application/vnd.oasis.opendocument.text';
const odt = (body) => writeZip([
  { name: 'mimetype', data: ODT, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:text>${body}</office:text></office:body></office:document-content>` },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODT}"/>\n</manifest:manifest>` },
]);
const link = (href) => `<text:p><text:a xlink:type="simple" xlink:href="${href}">x</text:a></text:p>`;
const picture = (href) => `<draw:frame><draw:image xlink:href="${href}" xlink:type="simple"/></draw:frame>`;
const noteOf = async (body) => (await openFile('letter.odt', odt(body))).hidden.find((n) => n.type === 'local-file-links')?.text;
const messageOf = (body) => readOdfMetadata(odt(body)).warnings.find((w) => w.type === 'local-file-links').message;

test('what each link becomes', () => {
  assert.equal(shortKind('C:\\Users\\jdoe\\Reports\\q3.xlsx'), 'file');
  assert.equal(shortKind('file:///C:/Users/jdoe/Budget.xlsx#Sheet1'), 'file');
  assert.equal(shortKind('C:\\Data\\Book1.xlsx!Sheet1!R1C1:R4C4'), 'file');
  assert.equal(shortKind('C:\\Users\\jdoe\\'), 'dot');
  assert.equal(shortKind('C:/Users/jdoe/'), 'dot');
  assert.equal(shortKind('/home/jdoe'), 'dot');
  assert.equal(shortKind('C:\\Users\\jdoe\\#top'), 'dot');
  assert.equal(shortKind('\\\\wsl$\\Ubuntu\\home\\jdoe'), 'dot');
  assert.equal(shortKind('\\\\server\\clients\\jdoe'), 'folder');
  assert.equal(shortKind('C:\\Projects\\Reports'), 'folder');
});

test('the words are true of every link they cover', () => {
  assert.equal(shortenedTo(['file']), 'to the file name');
  assert.equal(shortenedTo([]), 'to the file name');
  assert.equal(shortenedTo(['dot']), 'to ".", the folder the document is in');
  assert.equal(shortenedTo(['folder']), 'to the folder name');
  assert.equal(shortenedTo(['file', 'folder']), 'to the file or folder name');
  assert.equal(shortenedTo(['dot', 'file']), 'to the file name or to ".", the folder the document is in');
  assert.equal(shortenedTo(['dot', 'file', 'folder'], ['“', '”']), 'to the file or folder name or to “.”, the folder the document is in');
});

test('a link to a file still shortens to the file name', async () => {
  assert.match(await noteOf(link('/home/jdoe/notes.odt')), /“Remove everything” shortens it to the file name\.$/);
  assert.match(messageOf(link('/home/jdoe/notes.odt')), /"Remove everything" shortens it to the file name\.$/);
});

test('a folder that becomes "." says so', async () => {
  assert.equal(await noteOf(link('C:/Users/jdoe/')), 'A link in this document points to a folder on the computer it was made on, such as C:/Users/jdoe/, which can show a user name and folder names. “Remove everything” shortens it to “.”, the folder the document is in.');
  assert.match(messageOf(link('/home/jdoe')), /"Remove everything" shortens it to "\.", the folder the document is in\.$/);
});

test('a folder that keeps its last part shortens to the folder name', async () => {
  assert.match(await noteOf(link('\\\\server\\clients\\jdoe')), /“Remove everything” shortens it to the folder name\.$/);
});

test('links of more than one kind', async () => {
  assert.match(await noteOf(link('/home/jdoe/a.odt') + link('\\\\server\\clients\\jdoe')), /shortens them to the file or folder name\.$/);
  assert.match(await noteOf(link('C:\\Users\\jdoe\\') + picture('/home/jdoe/Pictures/logo.png')), /shortens them to the file name or to “\.”, the folder the document is in\.$/);
  assert.match(messageOf(link('C:\\Users\\jdoe\\') + link('\\\\server\\clients\\jdoe') + link('/home/jdoe/a.odt')), /shortens them to the file or folder name or to "\.", the folder the document is in\.$/);
});

test('a Word document says the same', () => {
  const T = { time: 0x6000, date: 0x5a21 };
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const rels = (list) => `${XML}<Relationships xmlns="${PR}">${list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
  const docx = (targets) => writeZip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', rels([['rId1', `${R}/officeDocument`, 'word/document.xml']])],
    ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
    ['word/_rels/document.xml.rels', rels(targets.map((t, i) => [`rId${i + 1}`, `${R}/hyperlink`, t, true]))],
  ].map(([name, data]) => ({ name, data, method: 8, ...T })));
  const w = (targets) => readOfficeMetadata(docx(targets)).warnings.find((x) => x.type === 'local-file-links');
  assert.match(w(['file:///C:\\Users\\jdoe\\']).message, /shortens it to "\.", the folder the document is in\.$/);
  assert.deepEqual(w(['file:///C:\\Users\\jdoe\\']).shortTo, ['dot']);
  assert.match(w(['file:///C:\\Users\\jdoe\\', 'file:///C:\\Users\\jdoe\\Reports\\q3.xlsx']).message, /shortens them to the file name or to "\.", the folder the document is in\.$/);
  assert.match(w(['file:///C:\\Users\\jdoe\\Reports\\q3.xlsx']).message, /shortens it to the file name\.$/);
});
