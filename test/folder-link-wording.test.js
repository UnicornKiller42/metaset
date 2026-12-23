// The note on links to files on the author's computer began "A link ...
// points to a file" when the link was to a folder too; it now says "a
// folder", or "files or folders" for links of both kinds. An SVG picture's
// link (href) says what it becomes as the other notes do: "to the folder
// name" or "to “.”" for a folder. In a PDF, the folder a Launch action
// starts its program in (/Win /D) is left out of the copy, not shortened,
// and the note says so.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { writeZip } from '../src/zip.js';
import { openFile } from '../src/ui-formats.js';
import { readOdfMetadata } from '../src/odf.js';
import { readOfficeMetadata } from '../src/office.js';
import { readMetadata } from '../src/pdf.js';
import { pointsTo, removeAllDoes } from '../src/local-paths.js';
import { svgLinkKinds } from '../src/image-meta.js';
import { makePdf, pages } from './helpers.js';

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const ODT = 'application/vnd.oasis.opendocument.text';
const odt = (body, svgs = []) => writeZip([
  { name: 'mimetype', data: ODT, method: 0 },
  { name: 'content.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3"><office:body><office:text>${body}</office:text></office:body></office:document-content>` },
  { name: 'META-INF/manifest.xml', data: `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">\n <manifest:file-entry manifest:full-path="/" manifest:media-type="${ODT}"/>\n</manifest:manifest>` },
  ...svgs.map((s, i) => ({ name: `Pictures/image${i + 1}.svg`, data: s })),
]);
const link = (href) => `<text:p><text:a xlink:type="simple" xlink:href="${href}">x</text:a></text:p>`;
const hidden = async (name, bytes, type) => (await openFile(name, bytes)).hidden.find((n) => n.type === type)?.text;
const odfWarning = (body, type = 'local-file-links') => readOdfMetadata(odt(body)).warnings.find((w) => w.type === type);

test('the words for what links point to', () => {
  assert.equal(pointsTo([]), 'a file');
  assert.equal(pointsTo(['file']), 'a file');
  assert.equal(pointsTo(['dot']), 'a folder');
  assert.equal(pointsTo(['folder'], true), 'folders');
  assert.equal(pointsTo(['dot', 'file']), 'a file or folder');
  assert.equal(pointsTo(['file', 'folder'], true), 'files or folders');
  assert.equal(pointsTo(['file'], true), 'files');
  assert.equal(removeAllDoes(1, ['file']), 'shortens it to the file name');
  assert.equal(removeAllDoes(2, ['file'], 1), 'shortens them to the file name and leaves out the folder a linked program starts in');
  assert.equal(removeAllDoes(2, [], 2), 'leaves out the folders linked programs start in');
});

test('a link to a folder points to a folder', async () => {
  assert.equal(await hidden('a.odt', odt(link('\\\\server\\clients\\jdoe')), 'local-file-links'),
    'A link in this document points to a folder on the computer it was made on, such as \\\\server\\clients\\jdoe, which can show a user name and folder names. “Remove everything” shortens it to the folder name.');
  const w = odfWarning(link('/home/jdoe'));
  assert.deepEqual(w.pointTo, ['dot']);
  assert.equal(w.message, '1 link points to a folder on the computer this was made on (/home/jdoe); "Remove everything" shortens it to ".", the folder the document is in.');
});

test('links to files and folders say both', async () => {
  assert.match(await hidden('a.odt', odt(link('/home/jdoe/a.odt') + link('C:\\Users\\jdoe\\')), 'local-file-links'),
    /^2 links in this document point to files or folders on the computer it was made on, /);
  assert.match(odfWarning(link('/home/jdoe/a.odt') + link('C:\\Users\\jdoe\\')).message, /^2 links point to files or folders on /);
  assert.match(odfWarning(link('/home/jdoe') + link('C:\\Users\\jdoe\\')).message, /^2 links point to folders on /);
  assert.match(odfWarning(link('/home/jdoe/a.odt') + link('/home/jdoe/b.odt')).message, /^2 links point to files on /);
});

test('a Word link to a folder says so too', () => {
  const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rels = (list) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
  const docx = writeZip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>`
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', rels([['rId1', `${R}/officeDocument`, 'word/document.xml']])],
    ['word/document.xml', `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p/></w:body></w:document>`],
    ['word/_rels/document.xml.rels', rels([['rId1', `${R}/hyperlink`, 'file:///C:\\Users\\jdoe\\', true]])],
  ].map(([name, data]) => ({ name, data, method: 8 })));
  const w = readOfficeMetadata(docx).warnings.find((x) => x.type === 'local-file-links');
  assert.match(w.message, /^1 link points to a folder on the computer this was made on /);
  assert.deepEqual(w.pointTo, ['dot']);
});

const SVG = (href) => `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink"><image xlink:href="${href}" width="1" height="1"/></svg>`;

test('what the links in an SVG become', () => {
  const bytes = (s) => new TextEncoder().encode(s);
  assert.deepEqual(svgLinkKinds(bytes(SVG('/home/jdoe/Pictures/beach.png'))), ['file']);
  assert.deepEqual(svgLinkKinds(bytes(SVG('C:\\Users\\jdoe\\'))), ['dot']);
  assert.deepEqual(svgLinkKinds(bytes(SVG('\\\\server\\clients\\jdoe'))), ['folder']);
  assert.deepEqual(svgLinkKinds(bytes(SVG('https://example.com/a.png'))), []);
  assert.deepEqual(svgLinkKinds(bytes('<p/>')), []);
});

test('an SVG picture that links to a folder', async () => {
  assert.equal(await hidden('a.odt', odt('', [SVG('\\\\server\\clients\\jdoe')]), 'image-camera-data'),
    'A picture in this document links to a folder on the computer it was made on, which can show a user name and folder names. metaset shortens the link to the folder name in the new copy.');
  assert.equal(await hidden('a.odt', odt('', [SVG('C:\\Users\\jdoe\\')]), 'image-camera-data'),
    'A picture in this document links to a folder on the computer it was made on, which can show a user name and folder names. metaset shortens the link to “.”, the folder the document is in, in the new copy.');
  assert.match(await hidden('a.odt', odt('', [SVG('/home/jdoe/a.png'), SVG('/home/jdoe')]), 'image-camera-data'),
    /^2 pictures in this document link to files or folders .* metaset shortens the links to the file name or to “\.”, the folder the document is in, in the new copy\.$/);
  const w = readOdfMetadata(odt('', [SVG('C:\\Users\\jdoe\\')])).warnings.find((x) => x.type === 'image-camera-data');
  assert.deepEqual(w.shortTo, ['dot']);
  assert.match(w.message, /^1 picture links to a folder on the computer it was made on; metaset shortens the link to "\.", the folder the document is in, in the new copy\.$/);
});

function linkPdf(action) {
  const ps = pages(['Links']).map(([n, b]) => (n === 3 ? [n, b.replace('/Type /Page', '/Type /Page /Annots [10 0 R]')] : [n, b]));
  return makePdf([{
    objects: [
      [1, '<< /Type /Catalog /Pages 2 0 R >>'],
      ...ps,
      [10, `<< /Type /Annot /Subtype /Link /Rect [0 0 10 10] /A ${action} >>`],
    ],
    trailer: '/Root 1 0 R',
  }]);
}
const pdfWarning = (action) => readMetadata(linkPdf(action)).warnings.find((w) => w.type === 'local-file-links');
const pdfNote = (action) => hidden('a.pdf', linkPdf(action), 'local-file-links');

test('a PDF link to a folder', async () => {
  const uri = '<< /S /URI /URI (file:///C:/Users/jdoe/) >>';
  assert.match(pdfWarning(uri).message, /^1 link points to a folder on .*; "Remove everything" shortens it to "\.", the folder the document is in\.$/);
  assert.equal(await pdfNote(uri),
    'A link in this document points to a folder on the computer it was made on, such as C:/Users/jdoe/, which can show a user name and folder names. “Remove everything” shortens it to “.”, the folder the document is in.');
});

test('the folder a Launch action starts in is left out, not shortened', async () => {
  const both = '<< /S /Launch /Win << /F (notepad.exe) /D (C:\\\\Users\\\\jdoe\\\\Documents) /P (C:\\\\Users\\\\jdoe\\\\Documents\\\\minutes.txt) >> >>';
  const w = pdfWarning(both);
  assert.deepEqual(w.shortTo, ['file']);
  assert.equal(w.startFolders, 1);
  assert.match(w.message, /^1 link points to a file on .*; "Remove everything" shortens it to the file name and leaves out the folder a linked program starts in\.$/);
  assert.match(await pdfNote(both), /^A link in this document points to a file on .* “Remove everything” shortens it to the file name and leaves out the folder a linked program starts in\.$/);
  const only = '<< /S /Launch /Win << /F (notepad.exe) /D (C:\\\\Users\\\\jdoe) >> >>';
  assert.deepEqual(pdfWarning(only).shortTo, []);
  assert.match(pdfWarning(only).message, /^1 link points to a folder on .*; "Remove everything" leaves out the folder a linked program starts in\.$/);
  assert.equal(await pdfNote(only),
    'A link in this document points to a folder on the computer it was made on, such as C:\\Users\\jdoe, which can show a user name and folder names. “Remove everything” leaves out the folder a linked program starts in.');
});
